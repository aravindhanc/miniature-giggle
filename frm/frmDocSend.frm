VERSION 5.00
Begin VB.Form frmDocSend 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Send Documents"
   ClientHeight    =   2364
   ClientLeft      =   48
   ClientTop       =   336
   ClientWidth     =   7032
   Icon            =   "frmDocSend.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2364
   ScaleWidth      =   7032
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtItem 
      Height          =   285
      Index           =   1
      Left            =   1680
      TabIndex        =   3
      Top             =   1320
      Width           =   4695
   End
   Begin VB.TextBox txtItem 
      Height          =   285
      Index           =   0
      Left            =   1680
      TabIndex        =   1
      Top             =   960
      Width           =   4695
   End
   Begin VB.OptionButton opt 
      Caption         =   "&Fax"
      Height          =   255
      Index           =   1
      Left            =   840
      TabIndex        =   2
      Top             =   1320
      Width           =   735
   End
   Begin VB.OptionButton opt 
      Caption         =   "&Email"
      Height          =   255
      Index           =   0
      Left            =   840
      TabIndex        =   0
      Top             =   960
      Width           =   855
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   0
      ScaleHeight     =   612
      ScaleWidth      =   7032
      TabIndex        =   6
      Top             =   1755
      Width           =   7035
      Begin VB.CommandButton btnsel 
         Caption         =   "&Cancel"
         Height          =   375
         Index           =   1
         Left            =   4680
         TabIndex        =   5
         Top             =   120
         Width           =   1095
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "&Send"
         Height          =   375
         Index           =   0
         Left            =   2040
         TabIndex        =   4
         Top             =   120
         Width           =   1095
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00808080&
         Index           =   0
         X1              =   0
         X2              =   6000
         Y1              =   0
         Y2              =   0
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00FFFFFF&
         Index           =   1
         X1              =   0
         X2              =   6000
         Y1              =   15
         Y2              =   15
      End
   End
   Begin VB.Label lblDoc 
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   1680
      TabIndex        =   12
      Top             =   120
      Width           =   3735
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Document Type:"
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   11
      Top             =   120
      Width           =   1455
   End
   Begin VB.Label lblRes 
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   1680
      TabIndex        =   10
      Top             =   360
      Width           =   2655
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Reservation #:"
      Height          =   255
      Index           =   1
      Left            =   360
      TabIndex        =   9
      Top             =   360
      Width           =   1215
   End
   Begin VB.Label lblCust 
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   1680
      TabIndex        =   8
      Top             =   600
      Width           =   4575
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Customer:"
      Height          =   255
      Index           =   0
      Left            =   360
      TabIndex        =   7
      Top             =   600
      Width           =   1215
   End
End
Attribute VB_Name = "frmDocSend"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub SaveHistory(sentType As String, docType As Integer, trip As Double, sendTo As String)
Dim txtSQL As String
Dim message As String
Dim totprice As Currency
Dim totPricef As Currency
Dim totrecf As Currency
Dim hist_status As String
Dim noncomm As Currency
Dim totCommItems As Currency
Dim Comm As Currency
Dim GSTVATComm As Currency
Dim TotPay As Currency
Dim AmtDue As Currency
Dim seq_no As Integer

    totprice = 0
    totPricef = 0

    hist_status = "V" & UCase(CStr(sentType))
    seq_no = 0
    
    'get max seq # for storing history item
    txtSQL = "SELECT isnull(max(seq_no) + 1, 1) as seq_no FROM fit_trip_history WHERE trip_id = " & Me.Tag
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        seq_no = RECSET(0)("seq_no")
    Else
        Exit Sub
    End If

    message = "Sent To: " & CStr(sendTo) & "; "

    If docType = 0 Then 'Invoice
        message = message & "Inv. Docs : "
        txtSQL = "SELECT DISTINCT trip_id FROM fit_trip_detail_supplier WHERE trip_id =  " & trip & " AND (pool_quantity IN (0,4) OR single_status = 4)"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            message = message & "On Req/Wlist - "
        End If
        
        txtSQL = "SELECT sale_curr, market_code, payment_code, deposit_due_amt, totprice, totPricef, totCommf, gst_vat_comm, totNonCommf, totRecf, markup_code, revision_number FROM trip_header_view1 WHERE trip_id = " & trip
        If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
            'insert into history
            'Create text to insert into history comments
            'write formulae For each item
            totprice = RECSET(0)("totPrice")
            totPricef = RECSET(0)("totPricef")
            noncomm = RECSET(0)("totNonCommf")
            totrecf = RECSET(0)("totRecf")
            If RECSET(0)("payment_code") = 1 Then  'Cash
                totCommItems = RECSET(0)("totPricef") - noncomm
                Comm = (RECSET(0)("totCommf") / (1 + RECSET(0)("gst_vat_comm")))
            Else
                totCommItems = (RECSET(0)("totPricef") / (1 + RECSET(0)("markup_code"))) - noncomm
                Comm = (RECSET(0)("totCommf") / (1 + RECSET(0)("gst_vat_comm"))) / (1 + RECSET(0)("markup_code"))
            End If
            GSTVATComm = RECSET(0)("totCommf") - (RECSET(0)("totCommf") / (1 + RECSET(0)("gst_vat_comm")))
            TotPay = totCommItems + noncomm - Comm - GSTVATComm
            If totrecf < RECSET(0)("deposit_due_amt") Then  'If the deposit is not paid
                AmtDue = RECSET(0)("deposit_due_amt") - totrecf
            Else
                AmtDue = TotPay - RECSET(0)("totRecf")
            End If
            message = message & "Res Rev No: " & RECSET(0)("revision_number") & ";  "
            message = message & "Total Comm Items: " & FormatNumber(totCommItems, 2, 0) & ";  "
            message = message & "Non Comm & taxes: " & FormatNumber(noncomm, 2, 0) & ";  "
            message = message & "Comm: " & FormatNumber(Comm, 2, 0) & ";  "
            message = message & "GST/VAT on Comm: " & FormatNumber(GSTVATComm, 2, 0) & ";  "
            message = message & "Tot Payable: " & FormatNumber(TotPay, 2, 0) & ";  "
            message = message & "Amt recd: " & FormatNumber(totrecf, 2, 0) & ";  "
            message = message & "Amt Due: " & FormatNumber(AmtDue, 2, 0)
        End If
    ElseIf docType = 1 Then 'Itinerary
        message = message & ". Itin. Docs."
    ElseIf docType = 2 Then 'Voucher
        message = message & ". Vchr. Docs."
    ElseIf docType = 3 Then 'Voucher
        message = message & ". Vchr. Docs."
    End If
    
    txtSQL = "INSERT INTO fit_trip_history (trip_id, seq_no, history_date, history_creator, history_action, comments, pricef, price)"
    txtSQL = txtSQL & "VALUES (" & trip & ", " & seq_no & ", getdate(), '" & FixQuote(gUSRID) & "', '" & UCase(hist_status) & "', '" & Left(Trim(message), 249) & "', CONVERT(money, '" & totprice & "'), CONVERT(money, '" & totPricef & "')) "
    If ATTEMPT(0, TRANSACTION, txtSQL, False) < 0 Then Exit Sub

End Sub
Private Sub btnsel_Click(Index As Integer)

Dim msg_id As Long
Dim attachName As String
Dim txtName$, txtAddress$, tmpString$, txtSQL$
Dim fmObj As Object
Dim frmTxt$
Dim frmGrpTxt$
Dim sort() As String
Dim subfrmTxt() As String
Dim param() As String
Dim rptTitle As String
Dim rptName As String
Dim s   As String
Dim captains_choice As Integer

frmTxt$ = ""
frmGrpTxt = ""
ReDim sort(0)
ReDim subfrmTxt(0)
ReDim param(0)

    Select Case Index
    Case 0:     'Send
        
        'select formula
        If Val(lblDoc.Tag) = 0 Then 'Invoice
            If Val(btnsel(0).Tag) > 0 Then
                tmpString$ = gRPTDIR
                s = tmpString$ & "invoice" & frmDoc.cmbComp.ItemData(frmDoc.cmbComp.ListIndex) & "_" & Val(btnsel(0).Tag) & ".rpt"

                If Len(Dir(s)) > 0 Then
                    tmpString$ = "invoice" & frmDoc.cmbComp.ItemData(frmDoc.cmbComp.ListIndex) & "_" & Val(btnsel(0).Tag) & ".rpt"
                Else
                    tmpString$ = "invoice" & frmDoc.cmbComp.ItemData(frmDoc.cmbComp.ListIndex) & ".rpt"
                End If
            Else
                tmpString$ = "invoice" & frmDoc.cmbComp.ItemData(frmDoc.cmbComp.ListIndex) & ".rpt"
            End If
            frmTxt$ = "{trip_header_view.trip_id} = " & Me.Tag
                        
            ReDim param(8)
            param(1) = ""
            param(2) = ""
            param(3) = ""
            param(4) = ""
            param(5) = ""
            'For Top Deck Bookings there is a visa page which is required
            'to be printed along with the invoice.
            'The visa page is determined by a code in the comments field
            'of a particular layour item, ie...Visa-HTAC
            ' #810 - Remove from Invoices coding relating to 'VISA' KT 11/3/14

'            txtSQL$ = "SELECT RTRIM(SUBSTRING(comments3, CHARINDEX('-', comments3) + 1, 50)) AS VisaCode FROM fit_trip_detail_supplier WHERE trip_id = " & Me.Tag & " AND supplier_type = 5 AND room_type_id = 198"
'            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
'                Do While Not RECSET(0).EOF
'                        If param(5) = "" Then
'                            param(5) = Trim(RECSET(0)("VisaCode"))
'                        Else
'                            param(5) = param(5) + "-" + Trim(RECSET(0)("VisaCode"))
'                        End If
'                        RECSET(0).MoveNext
'                Loop
'            Else 'if SQL statement fails
'                param(5) = ""
'            End If
            param(6) = 0
            param(7) = "N"
            param(8) = 0
            rptTitle = "Invoice"
            rptName = gRPTDIR & "invoice1_1.rpt"
        ElseIf Val(lblDoc.Tag) = 1 Then     'Itinerary
            captains_choice = 0
            txtSQL$ = "SELECT count(*) as cnt FROM dbo.fit_trip_detail_supplier WHERE dbo.fit_trip_detail_supplier.trip_id = " & Me.Tag & " AND package_id > 0 AND supplier_type = 0 AND brand_id = 10"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                If CInt(RECSET(0)("cnt")) > 0 Then
                    captains_choice = 1
                End If
            End If
        
            txtSQL$ = "SELECT dbo.udf_get_pax_list(dbo.trip_header.trip_id) as pax_list, dbo.trip_header.customer_id "
            txtSQL$ = txtSQL$ & " FROM dbo.trip_header WHERE dbo.trip_header.trip_id = " & Me.Tag
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                If RECSET(0)("customer_id") = 2234 Then
                    rptName = gRPTDIR & "itinerary_brendan.rpt"
                Else
                    If captains_choice = 1 Then
                        rptName = gRPTDIR & "itinerary_cc.rpt"
                    Else
                        rptName = gRPTDIR & "itinerary.rpt"
                    End If
                End If
            Else 'if SQL statement fails
                If captains_choice = 1 Then
                    rptName = gRPTDIR & "itinerary_cc.rpt"
                Else
                    rptName = gRPTDIR & "itinerary.rpt"
                End If
            End If
            rptTitle = "Itinerary"
            ReDim param(2)
            param(1) = CDbl(Me.Tag)
            param(2) = CStr(RECSET(0)("pax_list"))

        ElseIf Val(lblDoc.Tag) = 2 Then     'Voucher
            ReDim param(1)
            param(1) = CDbl(Me.Tag)
            rptTitle = "Voucher"
            txtSQL$ = "SELECT customer_id FROM trip_header WHERE trip_id = " & Me.Tag
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                If RECSET(0)("customer_id") = 2234 Then
                    rptName = gRPTDIR & "voucher_Brendan.rpt"
                Else
                    rptName = gRPTDIR & "voucher.rpt"
                End If
            Else 'if SQL statement fails
                rptName = gRPTDIR & "voucher.rpt"
            End If
        ElseIf Val(lblDoc.Tag) = 4 Then 'payment receipt
            If Val(btnsel(0).Tag) > 0 Then
                tmpString$ = gRPTDIR
                s = tmpString$ & "invoicecover" & frmDoc.cmbComp.ItemData(frmDoc.cmbComp.ListIndex) & "_" & Val(btnsel(0).Tag) & ".rpt"
                If Len(Dir(s)) > 0 Then
                    tmpString$ = "invoicecover" & frmDoc.cmbComp.ItemData(frmDoc.cmbComp.ListIndex) & "_" & Val(btnsel(0).Tag) & ".rpt"
                Else
                    tmpString$ = "invoicecover" & frmDoc.cmbComp.ItemData(frmDoc.cmbComp.ListIndex) & ".rpt"
                End If
            Else
                tmpString$ = "invoicecover" & frmDoc.cmbComp.ItemData(frmDoc.cmbComp.ListIndex) & ".rpt"
            End If
            frmTxt$ = "{trip_header_view.trip_id} = " & Me.Tag
            rptTitle = "Payment Receipt"
            rptName = gRPTDIR & tmpString$
        ElseIf Val(lblDoc.Tag) = 5 Then 'travel certificate
            frmTxt$ = "{trip_header_view.trip_id} = " & Me.Tag
            rptTitle = "Travel Certificate"
            rptName = gRPTDIR & "certificate.rpt"
        End If
        
        If opt(0).Value = True Then     'Send as Email
            If InStr(1, Trim(txtItem(0).Text), "@") <= 0 Then
                MsgBox "Invalid e-mail address. Please check", vbOKOnly, GetAppTitle
                txtItem(0).SetFocus
                Exit Sub
            End If
                      
            msg_id = GetId("MSG_ATTACH")
            attachName = msg_id & ".RTF"
            txtName = "Reservation [# " & Me.Tag & "] "
            Call SendReport("", rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt(), Trim(txtItem(0).Text), txtName, "", 1)
            Call SaveReport("", rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt(), Trim(txtItem(0).Text), txtName, attachName)
                  
            txtName$ = FixQuote(lblCust.Caption)
            txtAddress$ = Format(txtItem(0).Text)
            
            txtSQL$ = "INSERT INTO message(trip_id, message_id, message_code, supplier_id, message_type, message_status, creation_date, message_subject, message_content, usr_id, attachment_name, date_sent, recipient_name, recipient_address, message_source) VALUES (" & Me.Tag & ", " & CDbl(GetId("MESSAGE")) & ", 2, " & Val(lblCust.Tag) & ", '', 'Sent', getdate(), '" & FixQuote(lblDoc.Caption) & "', '" & FixQuote(lblDoc.Caption) & " Sent on " & Format(Now, gDateFmt) & " by " & FixQuote(gUSRName) & "', '" & FixQuote(gUSRID) & "', '" & attachName & "', getdate(), '" & txtName$ & "', '" & txtAddress$ & "', 'B')"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                Exit Sub
            End If
            If Val(lblDoc.Tag) = 2 Then 'If Voucher
                txtSQL$ = "UPDATE trip_header SET doc_date = getdate() WHERE trip_id = " & Me.Tag
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then Exit Sub
            End If
            Call SaveHistory("E", CInt(lblDoc.Tag), CDbl(Me.Tag), Trim(txtItem(0).Text))
        Else     'Send as Fax
            
            txtName = "Reservation [# " & Me.Tag & "] "
            Call SendReport("", rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt(), Trim(txtItem(1).Text), txtName, "", 1)
            
            txtSQL$ = "INSERT INTO message (trip_id, message_id, message_code, supplier_id, message_type, message_status, creation_date, message_subject, message_content, usr_id, attachment_name, date_sent, recipient_name, recipient_address) VALUES (" & Me.Tag & ", " & CDbl(GetId("MESSAGE")) & ", 2, " & Val(lblCust.Tag) & ", '', 'Sent', getdate(), '" & FixQuote(lblDoc.Caption) & "', '" & FixQuote(lblDoc.Caption) & " Sent on " & Format(Now, gDateFmt) & " by " & FixQuote(gUSRName) & "', '" & FixQuote(gUSRID) & "', '" & attachName & "', getdate(), '" & txtName & "', '" & txtAddress & gFax & "')"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                Exit Sub
            End If
            If Val(lblDoc.Tag) = 2 Then 'If Voucher
                txtSQL$ = "UPDATE trip_header SET doc_date = getdate() WHERE trip_id = " & Me.Tag
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    Exit Sub
                End If
            End If
            Call SaveHistory("F", CInt(lblDoc.Tag), CDbl(Me.Tag), Trim(txtItem(1).Text))
        End If
        Call MsgBox("Document sucessfully Sent.", vbOKOnly, GetAppTitle)
        
    Case 1: 'Cancel, Do Nothing
    
    End Select
    
    Unload Me

    
End Sub

Private Sub Form_Activate()

Dim txtSQL$

    txtSQL$ = "SELECT name, customer_id, e_mail, fax FROM trip_header_view1 WHERE trip_id = " & Me.Tag
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        lblRes.Caption = Format(Me.Tag)
        lblCust.Caption = Format(RECSET(0)("name"))
        lblCust.Tag = Val(Format(RECSET(0)("customer_id")))
        If Len(Format(RECSET(0)("e_mail"))) > 0 Then
            opt(0).Value = True
            txtItem(0).enabled = True
            txtItem(1).enabled = False
            txtItem(0).Text = Format(RECSET(0)("e_mail"))
            txtItem(1).Text = Format(RECSET(0)("fax"))
        Else
            opt(1).Value = True
            txtItem(0).enabled = False
            txtItem(1).enabled = True
            txtItem(0).Text = Format(RECSET(0)("e_mail"))
            txtItem(1).Text = Format(RECSET(0)("fax"))
        End If
    End If
    
End Sub
Private Sub opt_Click(Index As Integer)

    If Index = 0 Then
        txtItem(0).enabled = True
        txtItem(1).enabled = False
    Else
        txtItem(0).enabled = False
        txtItem(1).enabled = True
    End If
        
End Sub
