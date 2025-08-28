VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmARPrintBatch 
   Caption         =   "Receivables - Print and Move To Debtors"
   ClientHeight    =   9465
   ClientLeft      =   780
   ClientTop       =   1005
   ClientWidth     =   13260
   LinkTopic       =   "Form1"
   ScaleHeight     =   9465
   ScaleWidth      =   13260
   Visible         =   0   'False
   Begin VB.CommandButton btnsel 
      Caption         =   "&Close"
      Height          =   375
      Index           =   0
      Left            =   11640
      TabIndex        =   25
      Top             =   9000
      Width           =   1455
   End
   Begin VB.Frame Frame2 
      Height          =   8895
      Left            =   120
      TabIndex        =   12
      Top             =   0
      Width           =   13095
      Begin VB.TextBox txtMaxAttachments 
         Height          =   285
         Left            =   12000
         MaxLength       =   2
         TabIndex        =   9
         Text            =   "5"
         Top             =   5640
         Width           =   375
      End
      Begin VB.CommandButton btn 
         Caption         =   "Email"
         Height          =   375
         Index           =   2
         Left            =   11520
         TabIndex        =   8
         Top             =   4920
         Width           =   1455
      End
      Begin VB.CheckBox chkOpenItem 
         Caption         =   "Open Item Balance"
         Height          =   255
         Left            =   9600
         TabIndex        =   23
         Top             =   7080
         Width           =   1815
      End
      Begin VB.TextBox txt 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         ForeColor       =   &H00000000&
         Height          =   225
         Left            =   9360
         MaxLength       =   25
         TabIndex        =   3
         Top             =   1080
         Visible         =   0   'False
         Width           =   1065
      End
      Begin VB.ComboBox cmbBatch 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1080
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Tag             =   "city_id"
         Top             =   240
         Width           =   4935
      End
      Begin VB.CommandButton btn 
         Caption         =   "&Move To Debtors"
         Height          =   375
         Index           =   1
         Left            =   11520
         TabIndex        =   11
         Top             =   6600
         Width           =   1455
      End
      Begin VB.CheckBox chk 
         Caption         =   "Select &All"
         Height          =   255
         Left            =   120
         TabIndex        =   4
         Top             =   7080
         Width           =   1095
      End
      Begin VB.ComboBox cmbJType 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1320
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   8160
         Width           =   4335
      End
      Begin VB.ComboBox cmbJour 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1320
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   7800
         Width           =   4335
      End
      Begin VB.CommandButton btn 
         Caption         =   "&Print"
         Height          =   375
         Index           =   0
         Left            =   11520
         TabIndex        =   10
         Top             =   6120
         Width           =   1455
      End
      Begin VB.ComboBox cmbAcct 
         Height          =   315
         Left            =   6600
         TabIndex        =   7
         Tag             =   "account_number"
         Text            =   "cmbAcct"
         Top             =   7800
         Width           =   4215
      End
      Begin MSFlexGridLib.MSFlexGrid grd 
         Height          =   6135
         Left            =   120
         TabIndex        =   2
         Top             =   840
         Width           =   11295
         _ExtentX        =   19923
         _ExtentY        =   10821
         _Version        =   393216
         Cols            =   7
         AllowUserResizing=   1
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   315
         Index           =   0
         Left            =   9600
         TabIndex        =   1
         Top             =   240
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   104988675
         CurrentDate     =   36526
      End
      Begin VB.Label Label1 
         Caption         =   "Max Attachments :"
         Height          =   255
         Left            =   11520
         TabIndex        =   24
         Top             =   5400
         Width           =   1335
      End
      Begin VB.Label lbl 
         Caption         =   "Account Number"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   1320
         TabIndex        =   22
         Top             =   8520
         Width           =   3720
      End
      Begin VB.Label lblCur 
         Caption         =   "Hidden Currency Field"
         ForeColor       =   &H000000FF&
         Height          =   255
         Index           =   0
         Left            =   11280
         TabIndex        =   21
         Top             =   240
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Pay By:"
         Height          =   255
         Index           =   14
         Left            =   8880
         TabIndex        =   20
         Top             =   270
         Width           =   615
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Batch:"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   19
         Top             =   270
         Width           =   735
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
         TabIndex        =   18
         Top             =   8160
         Width           =   1095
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
         Top             =   7800
         Width           =   615
      End
      Begin VB.Label lblW 
         Caption         =   "Please click the 'X' column to process specific bookings."
         ForeColor       =   &H80000002&
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   16
         Top             =   600
         Width           =   4215
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Account:"
         Height          =   255
         Index           =   9
         Left            =   5760
         TabIndex        =   15
         Top             =   7800
         Width           =   735
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Debit"
         ForeColor       =   &H000000C0&
         Height          =   195
         Index           =   10
         Left            =   2640
         TabIndex        =   14
         Top             =   7560
         Width           =   375
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Credit"
         ForeColor       =   &H000000C0&
         Height          =   195
         Index           =   11
         Left            =   7170
         TabIndex        =   13
         Top             =   7560
         Width           =   405
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "E&xit"
         Index           =   0
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu optmnu 
         Caption         =   "&Print"
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Move To Debtors"
         Index           =   1
      End
   End
End
Attribute VB_Name = "frmARPrintBatch"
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
' kt-mod #APP-2915  2015-08-12 Antarctica Flights Invoice not working for tour class Itin TBA
' kt-mod #APP-4245  2016-09-08 Tour Sales Team Invoice Changes

Public lFormHeight             As Long
Public lFormWidth              As Long
Public Sub FillCell(ByVal strCoords As String, strText As String)
    Dim arrCoords() As String
    
    'get cell coordinates
    arrCoords = Split(strCoords, ",")
    'put the edited text into the cell
    grd.TextMatrix(arrCoords(0), arrCoords(1)) = strText
End Sub

Private Sub MoveReceivables()

Dim transNumber() As Long
Dim pay_by_date As String
Dim curType As String
Dim Description As String
Dim address_1 As String
Dim address_2 As String
Dim address_3 As String
Dim address_4 As String
Dim debit_credit As String
Dim AccNo As String
Dim base_amt As String
Dim foreign_amt As String
Dim i As Integer
Dim jType As String
Dim txtSQL$

    'Validate Exchange Rate
    For i = 1 To grd.Rows - 1
        If grd.TextMatrix(i, 1) = "x" And grd.TextMatrix(i, 2) <> "" Then
            If Not IsNumeric(grd.TextMatrix(i, 5)) Or Val(grd.TextMatrix(i, 5)) <= 0 Then
                MsgBox "Please enter a valid exchange rate.", vbOKOnly, GetAppTitle
                Exit Sub
            End If
        End If
    Next i
    
    'Validate Pay By Date
    If DTPick(0).Value < Now Then
        MsgBox "The Pay By date cannot be less then todays date.", vbOKOnly, GetAppTitle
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
    If cmbJType.ListIndex > -1 Then
        jType = Trim(Left(cmbJType.Text, InStr(cmbJType.Text, "-") - 1))
    Else
        jType = ""
    End If
            
    'Save Pay By Date
    If DTPick(0).Visible Then
        pay_by_date = Format(DTPick(0).Value, gDateFmt)
    Else
        pay_by_date = ""
    End If
    
    For i = 1 To grd.Rows - 1
        If grd.TextMatrix(i, 1) = "x" And grd.TextMatrix(i, 2) <> "" Then
            ReDim Preserve transNumber(i)
            'Get next available transction number
            transNumber(i) = GetId("TRANSACTION")
            If transNumber(i) <= 0 Then
                Me.Tag = 0
                MsgBox "Error Generating Transaction Number.  Please Try Again.", vbExclamation, GetAppTitle
                Exit Sub
            End If
        End If
    Next i

    'Move the selected reservations to the debtors accounts
    'In all cases the FULL AMOUNT of the reservation will be moved to debtors
    gDB.BeginTrans
    For i = 1 To grd.Rows - 1
        If grd.TextMatrix(i, 1) = "x" And grd.TextMatrix(i, 2) <> "" Then

            'Retrieve address details of customer
            txtSQL$ = "SELECT post_address_1, post_address_2, post_address_3, post_city + ', ' + post_state + ' ' + post_zip + ' '+ post_country as post_address_4, third_party_id FROM dbo.customer_view (nolock) WHERE customer_id = " & grd.TextMatrix(i, 6)
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                'Use address of third party(bill to address)
                If RECSET(0)("third_party_id") > 0 Then
                    txtSQL$ = "SELECT post_address_1, post_address_2, post_address_3, post_city + ', ' + post_state + ' ' + post_zip + ' '+ post_country as post_address_4 FROM dbo.customer_view (nolock) WHERE customer_id = " & RECSET(0)("third_party_id")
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
            Description = "Batch # " & Trim(Left(cmbBatch.Text, InStr(cmbBatch.Text, "-") - 1)) & "(" & Format(Now, "short date") & ")Move To Dbtr"
            
            'Retrieve Account Details
            txtSQL$ = "SELECT debit_credit, account_number FROM dbo.journal (nolock) WHERE company_code = " & fCompanyCode & " AND journal_code = '" & Left(cmbJour.Text, InStr(cmbJour.Text, "-") - 1) & "'"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                If RECSET(0).fields(0).Value = "D" Then
                    debit_credit = "D"
                ElseIf RECSET(0).fields(0).Value = "C" Then
                    debit_credit = "C"
                End If
                AccNo = Trim(RECSET(0)("account_number"))
            End If

            'Calculate and store the reservation amount in the default currency of the company
            base_amt = Format(grd.TextMatrix(i, 3) / grd.TextMatrix(i, 5), "###0.00;-###0.00")
            'Store the value of the reservation amount in the selling currency
            foreign_amt = Format(grd.TextMatrix(i, 3), "###0.00;-###0.00")

            'Insert record into Transaction File
            txtSQL$ = "INSERT INTO dbo.transaction_file (transaction_number,transaction_date, company_code, journal_code, journal_type, supplier_customer, customer, name, currency_code, exchange, check_mco, gross, net, debit_credit, open_item, status1, address_1, address_2, address_3, address_4, due_date, creator_id, description, paid_amt) VALUES"
            txtSQL$ = txtSQL$ & "(" & transNumber(i) & ", '" & Now & "'," & fCompanyCode & ", '" & Left(cmbJour.Text, InStr(cmbJour.Text, "-") - 1) & "', '" & jType & "', 'C', " & grd.TextMatrix(i, 6) & ",'" & FixQuote(grd.TextMatrix(i, 7)) & "', '" & grd.TextMatrix(i, 4) & "', " & grd.TextMatrix(i, 5) & ", '" & Trim(FixQuote(grd.TextMatrix(i, 8))) & "', " & base_amt & ", " & base_amt & ", '" & debit_credit & "', 1, 1, '" & Left(FixQuote(address_1), 49) & "', '" & Left(FixQuote(address_2), 49) & "', '" & Left(FixQuote(address_3), 49) & "', '" & Left(FixQuote(address_4), 49) & "', '" & Format(pay_by_date, gDateFmt) & "', '" & FixQuote(gUSRID) & "', '" & Left(FixQuote(Description), 49) & "',0)"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If

            'Insert leg 0 record into transaction_detail file
            txtSQL$ = "INSERT INTO dbo.transaction_detail (transaction_number, leg_number, debit_credit, account_number, apply_to, ref_number, app_local, app_us, created_by, description) VALUES"
            txtSQL$ = txtSQL$ & "(" & transNumber(i) & ", 0, '" & debit_credit & "', '" & AccNo & "', 'T', '', " & foreign_amt & ", " & base_amt & ", 2, '" & FixQuote(Description) & "')"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If

            'Insert Leg 1 into transaction_detail file
            txtSQL$ = "INSERT INTO dbo.transaction_detail (transaction_number, leg_number, debit_credit, account_number, apply_to, ref_number, transaction_type, description, app_local, app_us, created_by) VALUES"
            txtSQL$ = txtSQL$ & "(" & transNumber(i) & ", " & 1 & ", 'C', '" & Left(cmbAcct.Text, InStr(cmbAcct.Text, "-") - 1) & "', 'B', " & grd.TextMatrix(i, 2) & ", 'P', '" & FixQuote(Description) & "', " & foreign_amt & ", " & base_amt & ", 1)"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
            End If

            'Update trip header record - status1 and option date if the current status of the reservation is 'Q'
            txtSQL$ = "SELECT status1 FROM dbo.trip_header WHERE trip_id = " & grd.TextMatrix(i, 2)
            If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
                If RECSET(0)("status1") = "Q" Then    'Quote
                    txtSQL$ = "UPDATE trip_header SET status1 = 'O', followup_date = '" & DTPick(0).Value & "' WHERE trip_id = " & grd.TextMatrix(i, 2)
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                End If
            End If
            
            'Update total received in trip header record with LOCAL AMOUNT of the reservation
            'txtSQl$ = "UPDATE trip_header SET totRec = totRec + " & base_amt & ", totRecf = totRecf + " & foreign_amt & ", status2 = 'CI' WHERE trip_id = " & grd.TextMatrix(i, 2)
            txtSQL$ = "UPDATE dbo.trip_header SET totRec = totRec + " & base_amt & ", totRecf = totRecf + " & foreign_amt & " WHERE trip_id = " & grd.TextMatrix(i, 2)
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
            
            'Delete record from receivable file
            txtSQL$ = "DELETE FROM dbo.receivable WHERE trip_id = " & grd.TextMatrix(i, 2) & " AND batch_no = " & cmbBatch.ItemData(cmbBatch.ListIndex)
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
        End If
    Next i
    gDB.CommitTrans
    MsgBox "Selected Reservations have been moved to Debtors.", vbOKOnly, GetAppTitle

    'Reload grid with reservations from the receivable file
    txtSQL$ = "SELECT r.trip_id, '', r.trip_id as trip, r.amt, r.currency_code, '', r.customer_id, r.name, r.exchange, r.print_item, isnull(c.account_email, '') as account_email " & _
            " FROM dbo.receivable (nolock) as r " & _
            " LEFT JOIN dbo.customer (nolock) as c ON r.customer_id = c.customer_id " & _
            " WHERE batch_no = " & cmbBatch.ItemData(cmbBatch.ListIndex) & _
            " ORDER BY r.trip_id"
    Call CLEARGrid(grd, "x" & vbTab & "Res#" & vbTab & "Amount" & vbTab & "Currency" & vbTab & "Exchange" & vbTab & "Cust#" & vbTab & "Booking Customer" & vbTab & "Ticket#" & vbTab & "Invoice Printed" & vbTab & "Cust Email")
    Call LoadGrid(grd, txtSQL, "x" & vbTab & "Res#" & vbTab & "Amount" & vbTab & "Currency" & vbTab & "Exchange" & vbTab & "Cust#" & vbTab & "Booking Customer" & vbTab & "Ticket#" & vbTab & "Invoice Printed" & vbTab & "Cust Email")

    '*** OVERRIDE EXCHANGE RATE (occurs in 2 places in this module) ***
    'Exchange rate will be now be retrieved based on Transaction Date
    'As per discussions with Michael Fullard & Geoff Matters (3 Feb 2004)
    
    'Load grid with new exchange rates for each reservation
    For i = 1 To grd.Rows - 1
        txtSQL$ = "SELECT TOP 1 exchange FROM dbo.curr (nolock) WHERE currency_type = 2 AND base_currency = '" & lblCur(0).Caption & "' AND currency_code = '" & grd.TextMatrix(i, 4) & "' AND curr_start_date <= '" & Format(Now(), gDateFmt) & "' ORDER BY curr_start_date DESC"
        If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
            grd.TextMatrix(i, 5) = Format(RECSET(1).fields(0).Value, "#0.00000000")
        Else
            grd.TextMatrix(i, 5) = Format(0, "#0.00000000")
        End If
    Next i
    
    txt.Text = ""
    'clear tag
    txt.Tag = ""
    txt.Visible = False
    chk.Value = vbUnchecked

End Sub
Private Sub PrintReceivables()
Dim frmTxt$
Dim frmGrpTxt$
Dim sort() As String
Dim param() As String
Dim subfrmTxt() As String
Dim rptTitle As String
Dim rptName As String
Dim Selected As Boolean
Dim trips As String
Dim i As Integer
Dim txtSQL$

        Selected = False
        trips = ""
        For i = 1 To grd.Rows - 1
            If grd.TextMatrix(i, 1) = "x" And grd.TextMatrix(i, 2) <> "" Then
                Selected = True
                'Determine Trip Numbers selected
                If Trim(trips) = "" Then
                    trips = Val(grd.TextMatrix(i, 2))
                Else
                    trips = trips & ", " & Val(grd.TextMatrix(i, 2))
                End If

                If Trim(txtSQL$) = "" Then
                    txtSQL$ = "UPDATE dbo.receivable SET print_item = 1 WHERE batch_no = " & cmbBatch.ItemData(cmbBatch.ListIndex) & " AND trip_id = " & grd.TextMatrix(i, 2)
                Else
                    txtSQL$ = txtSQL & "; UPDATE dbo.receivable SET print_item = 1 WHERE batch_no = " & cmbBatch.ItemData(cmbBatch.ListIndex) & " AND trip_id = " & grd.TextMatrix(i, 2)
                End If
            End If
        Next i
        'If there were rows selected
        If Selected = True Then
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                Call MsgBox("Problem when saving information. Contact Helpdesk.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
            frmTxt$ = "{trip_header_view.trip_id} IN [" & trips & "]"
            ReDim param(8)
            param(1) = ""
            param(2) = ""
            param(3) = ""
            param(4) = ""
            param(5) = ""
            param(6) = 0
            If chkOpenItem.Value = vbChecked Then
                param(7) = "Y"
            Else
                param(7) = "N"
            End If
            param(8) = 0
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
            rptTitle = "Invoices"
            rptName = gRPTDIR & "invoice" & gCoID & "_" & gOffID & ".rpt"
            Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
        End If
End Sub

Private Sub btn_Click(Index As Integer)
    If txt.Tag <> "" Then
        FillCell txt.Tag, txt.Text
    End If
    optmnu_Click (Index)
End Sub

Private Sub btnsel_Click(Index As Integer)
    flemnu_Click (Index)
    
End Sub

Private Sub chk_Click()
    Dim i As Integer
    'Select/Deselect all rows
    If chk.Value = 1 Then
        For i = 1 To grd.Rows - 1
            grd.TextArray(i * grd.Cols + 1) = "x"
        Next i
    Else
        For i = 1 To grd.Rows - 1
            grd.TextArray(i * grd.Cols + 1) = ""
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
        Call ChooseText_wDash(cmbAcct, Trim(cmbAcct.Text))
        cmbAcct.SetFocus
    End If
End Sub
Private Sub SelectAcct()
Dim txtSQL$
Dim i As String
    
    i = Trim(cmbAcct.Text)
    txtSQL$ = "SELECT 0, account_number + '-' + description as acc_no, account_number FROM dbo.gl (nolock) WHERE company_code = " & gCoID & " AND account_number LIKE '" & FixQuote(i) & "%' AND active=1 ORDER BY acc_no"
    Call LoadBox(cmbAcct, txtSQL, -1)
    
End Sub

Private Sub cmbJour_Click()
Dim txtSQL$

    'Load journal type
    cmbJType.clear
    If cmbJour.ListIndex > -1 Then
        txtSQL$ = "SELECT 0, journal_type + '-' + description FROM dbo.journal_type (nolock) WHERE company_code = " & gCoID & " AND journal_code = '" & Left(cmbJour.Text, (InStr(cmbJour.Text, "-")) - 1) & "'"
        Call LoadBox(cmbJType, txtSQL, 0)
    End If
    
    txtSQL$ = "SELECT journal.account_number + '-' + gl.description, journal.debit_credit, open_sw FROM dbo.journal (nolock), dbo.gl (nolock) WHERE (journal.company_code = gl.company_code AND journal.account_number = gl.account_number) AND journal.company_code = " & gCoID & " AND journal_code = '" & Left(cmbJour.Text, (InStr(cmbJour.Text, "-")) - 1) & "'"
    If ATTEMPT(3, QUERY, txtSQL$, True) > 0 Then
        lbl(0).Caption = RECSET(3).fields(0).Value
        If RECSET(3)("open_sw") = "1" Then
            lbl(14).Visible = True
            DTPick(0).Visible = True
        Else
            lbl(14).Visible = False
            DTPick(0).Visible = False
        End If
    End If
        
    If Loading Then Exit Sub

End Sub


Private Sub cmbBatch_Click()
Dim txtSQL$
Dim i As Integer
    
    If cmbBatch.ListIndex > -1 Then
        'Load Grid with reservations from the receivable file
        txtSQL$ = "SELECT r.trip_id, '', r.trip_id as trip, r.amt, r.currency_code, r.exchange, r.customer_id, r.name, '', r.print_item, isnull(c.account_email, '') as account_email " & _
                " FROM dbo.receivable (nolock) as r " & _
                " LEFT JOIN dbo.customer (nolock) as c ON r.customer_id = c.customer_id " & _
                " WHERE r.batch_no = " & cmbBatch.ItemData(cmbBatch.ListIndex) & _
                " ORDER BY r.trip_id"
        Call CLEARGrid(grd, "x" & vbTab & "Res#" & vbTab & "Amount" & vbTab & "Currency" & vbTab & "Exchange" & vbTab & "Cust#" & vbTab & "Booking Customer" & vbTab & "Ticket#" & vbTab & "Invoice Printed" & vbTab & "Cust Email")
        Call LoadGrid(grd, txtSQL, "x" & vbTab & "Res#" & vbTab & "Amount" & vbTab & "Currency" & vbTab & "Exchange" & vbTab & "Cust#" & vbTab & "Booking Customer" & vbTab & "Ticket#" & vbTab & "Invoice Printed" & vbTab & "Cust Email")

        '*** OVERRIDE EXCHANGE RATE (occurs in 2 places in this module) ***
        'Exchange rate will be now be retrieved based on Transaction Date
        'As per discussions with Michael Fullard & Geoff Matters (3 Feb 2004)
        
        'Load grid with new exchange rates for each reservation
        For i = 1 To grd.Rows - 1
            txtSQL$ = "SELECT TOP 1 exchange FROM dbo.curr (nolock) WHERE currency_type = 2 AND base_currency = '" & lblCur(0).Caption & "' AND currency_code = '" & grd.TextMatrix(i, 4) & "' AND curr_start_date <= '" & Format(Now(), gDateFmt) & "' ORDER BY curr_start_date DESC"
            If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                grd.TextMatrix(i, 5) = Format(RECSET(1).fields(0).Value, "#0.00000000")
            Else
                grd.TextMatrix(i, 5) = Format(0, "#0.00000000")
            End If
        Next i

        'Format exchange rate
        'For i = 1 To grd.Rows - 1
        '    grd.TextMatrix(i, 5) = Format(Val(grd.TextMatrix(i, 5)), "#0.00000000")
        'Next i

        'Load Journal combo box
        txtSQL$ = "SELECT DISTINCT company_code FROM dbo.receivable (nolock) WHERE batch_no = " & cmbBatch.ItemData(cmbBatch.ListIndex)
        If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
            fCompanyCode = RECSET(1)("company_code")
            txtSQL$ = "SELECT 0, journal_code + '-' + description FROM dbo.journal (nolock) WHERE company_code = " & fCompanyCode & " AND type = 'R' ORDER by journal_code"
            Call LoadBox(cmbJour, txtSQL, 0)
            If Len(Trim(gARJour)) > 0 Then
                Call ChooseText_wDash(cmbJour, gARJour)
            End If
        End If
        
        'Load Account combo box
        txtSQL$ = "SELECT account_number, account_number + '-' + description as acc_no FROM dbo.gl (nolock) WHERE company_code = " & fCompanyCode & " AND active=1 ORDER BY acc_no"
        Call LoadBox(cmbAcct, txtSQL, -1)
        If Len(gARPayment) > 0 Then
            Call ChooseText_wDash(cmbAcct, gARPayment)
        End If

    End If
    If Loading = True Then Exit Sub
    gCHANGE = True

End Sub

Private Sub flemnu_Click(Index As Integer)
    If Index = 0 Then    'Cancel
        Unload Me
    End If
End Sub

Private Sub Form_Activate()
    Loading = False
End Sub

Private Sub Form_Load()
Dim txtSQL$

    Loading = True
    
    Call InitForm(Me)
    Call PlaceForm(Me)
  
    grd.Cols = 11
    grd.ColWidth(0) = 0
    grd.ColWidth(1) = 180   'x
    grd.ColWidth(2) = 900   'Reservation#
    grd.ColWidth(3) = 1000  'Amount
    grd.ColWidth(4) = 800   'Currency
    grd.ColWidth(5) = 1000  'Exchange
    grd.ColWidth(6) = 800   'Customer#
    grd.ColWidth(7) = 2500  'Customer Name
    grd.ColAlignment(7) = flexAlignLeftCenter
    grd.ColWidth(8) = 1400  'Ticket#
    grd.ColAlignment(8) = flexAlignRightCenter
    grd.ColWidth(9) = 1200  'Invoice Printed
    grd.ColWidth(10) = 1500    'Customer Email Address
    
    DTPick(0).Format = dtpCustom
    DTPick(0).CustomFormat = gDateFmt
    DTPick(0).Value = Format(DateAdd("d", 28, Now), gDateFmt)

    'Load Currency combo box
    txtSQL$ = "SELECT currency_code FROM dbo.company (nolock) WHERE company_code = " & gCoID
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        lblCur(0).Caption = RECSET(0)("currency_code")
    End If
    
    'Load batch combo box
    txtSQL$ = "SELECT DISTINCT batch_no, CONVERT(varchar, batch_no) + ' - ' + user_id FROM dbo.receivable (nolock) WHERE company_code = " & gCoID & " AND office_id = " & gOffID & " AND batch_type = 'M' ORDER BY batch_no DESC"
    Call LoadBox(cmbBatch, txtSQL, 0)
   
    gCHANGE = False
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub grd_Click()
    If Loading Then Exit Sub
    If grd.row > 0 Then
        If (grd.col = 3 Or grd.col = 5 Or grd.col = 8) Then
            If grd.col = 3 Then
                txt.MaxLength = 10
            ElseIf grd.col = 5 Then
                txt.MaxLength = 10
            ElseIf grd.col = 8 Then
                txt.MaxLength = 25
            End If
            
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
            txt.ZOrder 0
        ElseIf grd.col = 1 Then
            If grd.TextArray(grd.row * grd.Cols + 1) = "" Then
                grd.Text = "x"
            Else
                grd.Text = ""
            End If
        End If
    End If
End Sub

Private Sub grd_MouseUp(Button As Integer, Shift As Integer, x As Single, Y As Single)
   ' If this is not row 0, do nothing.
    If grd.MouseRow <> 0 Then Exit Sub

    ' Sort by the clicked column.
    SortByColumn grd.MouseCol
End Sub

Private Sub grd_Scroll()
    txt.ZOrder 1
End Sub

Private Sub optmnu_Click(Index As Integer)

    Select Case Index
    Case 0:     'Print Invoices
        If (cmbBatch.Text = "") Then Exit Sub
        If MsgBox("Are you sure you want to PRINT the selected Reservation(s)?", vbYesNo, GetAppTitle) = vbNo Then Exit Sub
        Call PrintReceivables
    Case 1:     'Move Receivables
        If (cmbBatch.Text = "") Then Exit Sub
        If MsgBox("Are you sure you want to MOVE the selected Reservation(s) to Debtors?", vbYesNo, GetAppTitle) = vbNo Then Exit Sub
        Call MoveReceivables
    Case 2:     'Print Receivables
        If (cmbBatch.Text = "") Then Exit Sub
        If MsgBox("Are you sure you want to EMAIL the selected Reservation(s) to Customers?", vbYesNo, GetAppTitle) = vbNo Then Exit Sub
        Call EmailInvoices
    End Select

End Sub
Private Sub EmailInvoices()
Dim i As Integer
Dim frmTxt As String
Dim frmGrpTxt As String
Dim rptName As String
Dim rptTitle As String
Dim param() As String
Dim sort() As String
Dim subfrmTxt() As String
Dim sender As String
Dim messageText As String
Dim eNm As Long, eTxt As String
Dim attach As String
Dim Office As Integer
Dim Country As Integer
Dim Market As Integer
Dim ANT As Integer
Dim cmd As ADODB.Command
Dim subject As String
Dim prevCust As Long
Dim currCust As Long
Dim prevEmailAddr As String
Dim currEmailAddr As String
Dim attachmentCount As Integer
Dim arrAttachment() As String
Dim txtSQL$
Dim Brand As Integer

    'Validate Maximum Attachments
    If txtMaxAttachments.Text = "" Or txtMaxAttachments.Text = "0" Then
        MsgBox "Please enter a valid number for the Maximum Attachments.", vbExclamation, GetAppTitle
        Exit Sub
    End If
    
    'Validate all the selected customers have an Accounts email value
    For i = 1 To grd.Rows - 1
        If grd.TextMatrix(i, 1) = "x" And grd.TextMatrix(i, 2) <> "" Then
            If grd.TextMatrix(i, 10) = "" Then
                MsgBox "Customer - (" & grd.TextMatrix(i, 6) & ") " & Trim(grd.TextMatrix(i, 7)) & " does not contain an Accounts Email Address. Please amend the customer details and then REDO this process again.", vbExclamation, GetAppTitle
                Exit Sub
            End If
        End If
    Next i

    'Sort the grid by the Customer column.
    SortByColumn 7

    sender = "AccountsInvoices@aptouring.com.au"
    
    subject = "APT Group - Invoices"
    messageText = "Please find your current invoices attached." & vbCrLf & vbCrLf
    messageText = messageText & "Note: This message has been sent from an account which is not monitored. Please do not reply to this email."

    prevCust = 0
    currCust = 0
    attachmentCount = 0
    ReDim arrAttachment(0)
    
    For i = 1 To grd.Rows - 1
        If grd.TextMatrix(i, 1) = "x" And grd.TextMatrix(i, 2) <> "" Then
            
            prevCust = currCust
            currCust = grd.TextMatrix(i, 6)
            prevEmailAddr = currEmailAddr
            currEmailAddr = Trim(grd.TextMatrix(i, 10))
            
            If (prevCust > 0 And prevCust <> currCust) Or (attachmentCount >= CInt(txtMaxAttachments.Text)) Then
            
                Call EmailFile(25, "smtp_cheltenham", sender, prevEmailAddr, "", subject, messageText, arrAttachment(), eNm, eTxt)
            
                attachmentCount = 0
                ReDim arrAttachment(0)
            End If

            ReDim param(8)
            param(1) = ""
            param(2) = ""
            param(3) = ""
            param(4) = ""
            param(5) = ""
            param(6) = 0
            param(7) = "N"
            param(8) = 0
            
            If chkOpenItem.Value = True Then
                param(7) = "Y"
            End If
            
            frmTxt$ = "{trip_header_view.trip_id} = " & CLng(grd.TextMatrix(i, 2))
            'KC Mod 1794 7/7/5
            'If Hampton office and customer is NZ, print NZ invoice.
            ' APP-4245
            txtSQL$ = "SELECT brand, department_id FROM dbo.trip_header_view (nolock) WHERE trip_id = " & CLng(grd.TextMatrix(i, 2))
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                If Not IsNull(RECSET(0)("brand")) Then
                    Brand = RECSET(0)("brand")
                End If
            End If
            Office = gOffID
            ' APP-4245 Start
            If RECSET(0)("department_id") = "105" And (Brand = 10 Or Brand = 20) Then Office = 18
            ' APP-4245 End
            If Office = 1 Or Office = 14 Then 'if hampton or Connections office
                Set cmd = New ADODB.Command
                cmd.ActiveConnection = gDB
                cmd.CommandText = "dbo.usp_get_cust_country_from_trip_header"
                cmd.Parameters.Append cmd.CreateParameter("@trip", adInteger, adParamInput, , CLng(grd.TextMatrix(i, 2)))
                cmd.Parameters.Append cmd.CreateParameter("@country", adSmallInt, adParamOutput, , 0)
                cmd.Parameters.Append cmd.CreateParameter("@market", adSmallInt, adParamOutput, , 0)
                cmd.Execute Options:=adExecuteNoRecords
                Country = cmd(1).Value
                Market = cmd(2).Value
                Set cmd = Nothing
                If Country = 79 Then  'NZ
                    Office = 7
                'KC 9 Oct 2006
                'Mod 2166
                'If customer is in US/Canada, get LA invoice
                'KC Mod 2407, 5 July 2007
                'add Brazil, Mexico, and Argentina
                ElseIf Country = 1 Or Country = 46 Or Country = 45 Or Country = 70 Then   'USA/Canada
                    Office = 9
                'KC 16 July 2006
                'Mod 2037
                'If UK/Europe/German market code, get UK invoice
                ElseIf Market = 7 Or Market = 8 Or Market = 9 Then
                    'Market in UK, Europe, or Germany
                    Office = 8
                End If
            ElseIf Office = 18 Then
                ' #APP-2915
                txtSQL$ = "SELECT DISTINCT brand_id FROM dbo.fit_trip_detail_supplier (nolock) WHERE trip_id = " & CLng(grd.TextMatrix(i, 2)) & " AND brand_id = 20"
                'txtSQL$ = "SELECT DISTINCT tour_classification_id FROM dbo.fit_trip_detail_supplier (nolock) WHERE trip_id = " & CLng(grd.TextMatrix(i, 2)) & " AND tour_classification_id = 47"
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    If Not IsNull(RECSET(0)("brand_id")) Then
                        ANT = True
                    End If
                End If
            End If
            'For Top Deck Bookings there is a visa page which is required
            'to be printed along with the invoice.
            'The visa page is determined by a code in the comments field
            'of a particular layour item, ie...Visa-HTAC
            ' #810 - Remove from Invoices coding relating to 'VISA' KT 11/3/14
            param(5) = ""
'            txtSQL$ = "SELECT RTRIM(SUBSTRING(comments3, CHARINDEX('-', comments3) + 1, 50)) AS VisaCode FROM dbo.fit_trip_detail_supplier (nolock) WHERE trip_id = " & CLng(grd.TextMatrix(i, 2)) & " AND supplier_type = 5 AND room_type_id = 198"
'            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
'                Do Until RECSET(0).EOF
'                    If param(5) = "" Then
'                        param(5) = RECSET(0)("VisaCode")
'                    Else
'                        param(5) = param(5) + "-" + RECSET(0)("VisaCode")
'                    End If
'                    RECSET(0).MoveNext
'                Loop
'            End If
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
            rptTitle = "Invoice"
            rptName = gRPTDIR & "invoice" & gCoID & "_" & Office
            If ANT Then
                rptName = rptName & "_ANT"
            End If
            rptName = rptName & ".rpt"
            
            attach = "Invoice_" & CStr(grd.TextMatrix(i, 2)) & "_" & Format(Now(), "dMMMyyyyhhmmss") & ".pdf"
            Call SaveReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt(), "", subject, attach)
            
            txtSQL = "INSERT INTO dbo.message (trip_id, message_id, supplier_id, date_sent, message_type, message_status, usr_id, message_subject, message_content, creation_date, message_code, attachment_name, recipient_name, recipient_address, message_source, message_contact_id, allotment_id, allotment_date)"
            txtSQL = txtSQL & " VALUES (" & grd.TextMatrix(i, 2) & ", " & CDbl(GetId("MESSAGE")) & ", 0, getdate(), 'O', 'Sent', '" & FixQuote(gUSRID) & "', '" & FixQuote(subject) & "', '" & FixQuote(messageText) & "', getdate(), 0, '" & attach & "', '" & currEmailAddr & "', '" & currEmailAddr & "', 'B', 0, null, null)"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                MsgBox "Failed to save the invoice for Reservation " & grd.TextMatrix(i, 2) & ".", vbExclamation, GetAppTitle
                Exit Sub
            End If
            
            ReDim Preserve arrAttachment(UBound(arrAttachment) + 1)
            arrAttachment(UBound(arrAttachment)) = gATTACHDIR & attach
            
            attachmentCount = attachmentCount + 1
                        
        End If
    Next i
    
    ' Send the remaining email
    If UBound(arrAttachment) > 0 Then
    
        Call EmailFile(25, "smtp_cheltenham", sender, currEmailAddr, "", subject, messageText, arrAttachment(), eNm, eTxt)
    
    End If
    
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
Private Sub SortByColumn(ByVal sort_column As Integer)
Dim m_SortColumn As Integer
Dim m_SortOrder As Integer

    ' Hide the FlexGrid.
    grd.Visible = False
    grd.Refresh

    ' Sort using the clicked column.
    grd.col = sort_column
    grd.ColSel = sort_column
    grd.row = 0
    grd.rowsel = 0

    ' If this is a new sort column, sort ascending.
    ' Otherwise switch which sort order we use.
    If m_SortColumn <> sort_column Then
        m_SortOrder = flexSortGenericAscending
    ElseIf m_SortOrder = flexSortGenericAscending Then
        m_SortOrder = flexSortGenericDescending
    Else
        m_SortOrder = flexSortGenericAscending
    End If
    grd.sort = m_SortOrder

    ' Restore the previous sort column's name.
    If m_SortColumn >= 0 Then
        grd.TextMatrix(0, m_SortColumn) = _
            mId$(grd.TextMatrix(0, m_SortColumn), 3)
    End If

    ' Display the new sort column's name.
    m_SortColumn = sort_column
    If m_SortOrder = flexSortGenericAscending Then
        grd.TextMatrix(0, m_SortColumn) = grd.TextMatrix(0, m_SortColumn)
    Else
        grd.TextMatrix(0, m_SortColumn) = grd.TextMatrix(0, m_SortColumn)
    End If

    ' Display the FlexGrid.
    grd.Visible = True
End Sub

Private Sub txtMaxAttachments_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Or KeyAscii = 9 Or KeyAscii = 32 Or KeyAscii = 43 Or (KeyAscii >= 48 And KeyAscii <= 57) Then
        KeyAscii = KeyAscii
    Else
        KeyAscii = 0
    End If
End Sub
