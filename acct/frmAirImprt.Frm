VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmAirImprt 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Import Air Records"
   ClientHeight    =   8535
   ClientLeft      =   1695
   ClientTop       =   1590
   ClientWidth     =   11205
   ForeColor       =   &H80000008&
   Icon            =   "frmAirImprt.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   8535
   ScaleWidth      =   11205
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton btnAdm 
      Caption         =   "Import"
      Height          =   375
      Index           =   0
      Left            =   8880
      TabIndex        =   16
      Top             =   720
      Width           =   1335
   End
   Begin MSFlexGridLib.MSFlexGrid grdAir 
      Height          =   6495
      Left            =   120
      TabIndex        =   5
      Top             =   1320
      Width           =   10935
      _ExtentX        =   19288
      _ExtentY        =   11456
      _Version        =   393216
      AllowUserResizing=   3
   End
   Begin VB.CommandButton btnAdm 
      Caption         =   "Save"
      Height          =   375
      Index           =   2
      Left            =   7200
      TabIndex        =   6
      Top             =   8040
      Width           =   1095
   End
   Begin VB.Frame fraCrs 
      Caption         =   "CRS"
      Height          =   1095
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   3375
      Begin VB.TextBox txtItem 
         Height          =   285
         Index           =   0
         Left            =   1560
         TabIndex        =   2
         Top             =   240
         Width           =   1695
      End
      Begin VB.TextBox txtItem 
         Height          =   285
         Index           =   1
         Left            =   1560
         TabIndex        =   4
         Top             =   600
         Width           =   1695
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "Queue #:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   18
         Left            =   240
         TabIndex        =   1
         Top             =   240
         Width           =   735
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "Reference Key:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   3
         Top             =   600
         Width           =   1215
      End
   End
   Begin VB.Frame fraS 
      Caption         =   "Air Server"
      Height          =   1095
      Left            =   3720
      TabIndex        =   8
      Top             =   120
      Width           =   4935
      Begin VB.TextBox txtItem 
         Height          =   285
         Index           =   4
         Left            =   1320
         TabIndex        =   14
         Top             =   720
         Width           =   1455
      End
      Begin VB.TextBox txtItem 
         Height          =   285
         Index           =   3
         Left            =   3840
         TabIndex        =   12
         Top             =   360
         Width           =   855
      End
      Begin VB.TextBox txtItem 
         Height          =   285
         Index           =   2
         Left            =   1320
         TabIndex        =   10
         Top             =   360
         Width           =   1935
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "Time Out Sec:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   13
         Top             =   720
         Width           =   1095
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "Port:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   2
         Left            =   3240
         TabIndex        =   11
         Top             =   360
         Width           =   495
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "IP Address:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   1
         Left            =   360
         TabIndex        =   9
         Top             =   360
         Width           =   855
      End
   End
   Begin VB.CommandButton btnAdm 
      Caption         =   "Cancel"
      Height          =   375
      Index           =   4
      Left            =   9840
      TabIndex        =   7
      Top             =   8040
      Width           =   1095
   End
   Begin VB.Label lblMsg 
      Caption         =   " * IMPORTING ... Please Wait...It may take some time to complete the import."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   375
      Left            =   120
      TabIndex        =   15
      Top             =   8040
      Visible         =   0   'False
      Width           =   6855
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Import Records"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Save Records"
         Index           =   2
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
Attribute VB_Name = "frmAirImprt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.
Dim Loading As Integer

Private Sub btnAdm_Click(Index As Integer)

    Call flemnu_Click(Index)
    
End Sub


Private Sub flemnu_Click(Index As Integer)
Dim i As Integer
Dim j   As Integer
Dim sup As Integer
Dim tkt_code As Integer
Dim trip As Long
Dim pax As Long
Dim cust As Long
Dim start_date As Date
Dim iss_date As Date
Dim txtSQL$, custname$, iata$, exchg$, con_ex$
Dim Comm As Single
Dim bRec As Boolean
Dim myObj As New AClient.AClientc
Dim gst_vat_comm As Double

    Select Case Index
    Case 0:     'Import Records
        If Not IsNumeric(txtItem(0).Text) Then
            MsgBox "Queue # must be numeric.", vbOKOnly, GetAppTitle
            Exit Sub
        End If
        lblMsg.Visible = True
        
        myObj.QueNumber = txtItem(0).Text
        myObj.ReferenceIn = "R"
        myObj.ReferenceKey = txtItem(1).Text
        
        myObj.address = Trim$(txtItem(2).Text)
        myObj.Port = Trim$(txtItem(3).Text)
        myObj.TimeOut = txtItem(4).Text
        myObj.SkipTCPIPStartup = True
        If myObj.ConnectToServer Then
        
            If myObj.GetTicketsFromQue Then
                grdAir.TextMatrix(0, 1) = "Date"
                grdAir.TextMatrix(0, 2) = "Res #"
                grdAir.TextMatrix(0, 3) = "Airline"
                grdAir.TextMatrix(0, 4) = "Ticket #"
                grdAir.TextMatrix(0, 5) = "Comm"
                grdAir.TextMatrix(0, 6) = "Fare"
                grdAir.TextMatrix(0, 7) = "Tax"
                grdAir.TextMatrix(0, 8) = "GST/VAT"
                grdAir.TextMatrix(0, 9) = "FOP"
                grdAir.TextMatrix(0, 10) = "Pax Name"
                grdAir.TextMatrix(0, 11) = "# Docs"
                grdAir.TextMatrix(0, 12) = "Exchange Ticket"
                grdAir.Rows = myObj.TicketCount + 1
                bRec = False
                For i = 1 To myObj.TicketCount
                    For j = i To 1 Step -1
                        If grdAir.TextMatrix(j, 4) = Trim$(myObj.TKTNumber(i)) Then
                            bRec = True
                            'var = true
                            Exit For
                        End If
                    Next j
                   
                    If bRec = False Then
                        grdAir.TextMatrix(i, 1) = Format(myObj.Issued(i), "d mmm yyyy")
                        grdAir.TextMatrix(i, 2) = Trim$(myObj.Reference(i))
                        grdAir.TextMatrix(i, 3) = Trim$(myObj.Carrier(i))
                        'Refunds have an apostrophe in the ticket number(needs to be removed)
                        grdAir.TextMatrix(i, 4) = Trim$(Replace(myObj.TKTNumber(i), "'", ""))
                        'Refunds have the value of "P9"(replace with 0.00)
                        If IsNumeric(myObj.Comm(i)) = True Then
                            grdAir.TextMatrix(i, 5) = Trim$(myObj.Comm(i))
                        Else
                            grdAir.TextMatrix(i, 5) = ".00"
                        End If
                        grdAir.TextMatrix(i, 6) = Trim$(myObj.Fare(i))
                        grdAir.TextMatrix(i, 7) = Trim$(myObj.tax(i))
                        'The GST/VAT amount is returned with the letter "D" at the front and must be removed
                        grdAir.TextMatrix(i, 8) = Trim$(mId(myObj.Tax1(i), 2))
                        grdAir.TextMatrix(i, 9) = Trim$(myObj.FOP(i))
                        grdAir.TextMatrix(i, 10) = Trim$(FixQuote(myObj.PaxName(i)))
                        If Val(Trim$(myObj.NumDocs(i))) <= 0 Then
                            grdAir.TextMatrix(i, 11) = 1
                        Else
                            grdAir.TextMatrix(i, 11) = Trim$(myObj.NumDocs(i))
                        End If
                        grdAir.TextMatrix(i, 12) = Trim$(myObj.ExchangedFor(i))
                    End If
                Next i
            Else        ' Error during query
                MsgBox "Ticket Capture Failed!"
            End If
            myObj.Disconnect
            lblMsg.Visible = False
        Else
            MsgBox "Connect Failed!"
        End If
    
    Case 1:     'dash
    
    Case 2:     'Save
        gDB.BeginTrans
        For i = 1 To grdAir.Rows - 1
            If Len(Trim$(grdAir.TextMatrix(i, 4))) > 0 Then
                If Not IsDate(mId(grdAir.TextMatrix(i, 1), 1, 2) & " " & mId(grdAir.TextMatrix(i, 1), 3, 3) & " " & mId(grdAir.TextMatrix(i, 1), 6, 2)) Then
                    iss_date = Now
                Else
                    iss_date = mId(grdAir.TextMatrix(i, 1), 1, 2) & " " & mId(grdAir.TextMatrix(i, 1), 3, 3) & " " & mId(grdAir.TextMatrix(i, 1), 6, 2)
                End If
                If Val(grdAir.TextMatrix(i, 2)) <= 0 Then
                    trip = 0
                    pax = 0
                    cust = 0
                    iata$ = ""
                    start_date = Now
                Else
                    trip = Val(grdAir.TextMatrix(i, 2))
                    txtSQL$ = "SELECT customer_id, IATA_number, start_date FROM trip_header_acct_view WHERE trip_id = " & trip
                    If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
                        cust = RECSET(0)("customer_id")
                        iata$ = RECSET(0)("iata_number")
                        start_date = RECSET(0)("start_date")
                    Else
                        cust = 0
                        iata$ = ""
                        start_date = Now
                    End If
                    If InStr(grdAir.TextMatrix(i, 10), " ") > 0 Then
                        txtSQL$ = "SELECT pax_id FROM pax_list WHERE trip_id = " & trip & " AND last_name LIKE '%" & FixQuote(Left$(grdAir.TextMatrix(i, 10), InStr(grdAir.TextMatrix(i, 10), " ") - 1)) & "%' AND first_name LIKE '%" & FixQuote(Right$(grdAir.TextMatrix(i, 10), Len(grdAir.TextMatrix(i, 10)) - InStr(grdAir.TextMatrix(i, 10), " "))) & "%'"
                    Else
                        txtSQL$ = "SELECT pax_id FROM pax_list WHERE trip_id = " & trip & " AND (last_name LIKE '%" & FixQuote(grdAir.TextMatrix(i, 10)) & "%' OR first_name LIKE '%" & FixQuote(grdAir.TextMatrix(i, 10)) & "%')"
                    End If
                    If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
                        pax = RECSET(0)("pax_id")
                    Else
                        pax = 0
                    End If
                End If
                
                txtSQL$ = "SELECT supplier_id FROM supplier_air WHERE airline_code = '" & grdAir.TextMatrix(i, 3) & "'"
                If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
                    sup = RECSET(0)("supplier_id")
                Else
                    gDB.RollbackTrans
                    MsgBox "Cannot find Airline " & grdAir.TextMatrix(i, 3) & " in the database.  Please enter the supplier to the database before continuing.", vbOKOnly, GetAppTitle
                    Exit Sub
                End If
                
                Select Case grdAir.TextMatrix(i, 8)
                Case "CA"   'Cash
                    tkt_code = 2
                Case "CC"   'Credit Card
                    tkt_code = 10
                Case Else
                    tkt_code = 2
                End Select
                
                If Len(grdAir.TextMatrix(i, 12)) > 0 Then
                    exchg$ = mId(grdAir.TextMatrix(i, 12), 4, Len(grdAir.TextMatrix(i, 12)) - 3)
                    con_ex$ = "EX"
                Else
                    exchg$ = ""
                    con_ex$ = ""
                End If
                If Val(grdAir.TextMatrix(i, 5)) > 0 Or Val(grdAir.TextMatrix(i, 6)) > 0 Then
                    Comm = Val(grdAir.TextMatrix(i, 5)) / (Val(grdAir.TextMatrix(i, 6)) + Val(grdAir.TextMatrix(i, 5)))
                Else
                    Comm = 0
                End If
                'Calculate gst on commission
                'Assume gst is 10%
                If Val(grdAir.TextMatrix(i, 8)) > 0 Then
                    gst_vat_comm = Val(grdAir.TextMatrix(i, 5)) * 0.1
                Else
                    gst_vat_comm = 0
                End If
                txtSQL$ = "SELECT ticket_no, gross_amount - comm_amount, trip_id FROM arc WHERE ticket_no = '" & Trim$(grdAir.TextMatrix(i, 4)) & "'"
                If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
                    For j = 0 To Val(grdAir.TextMatrix(i, 11)) - 1
                        'UPDATE trip_header, reduce totPayAir
                        txtSQL$ = "UPDATE trip_header SET totpayair = totpayair - " & RECSET(0).Fields(1).Value & " WHERE trip_id = " & RECSET(0)("trip_id")
                        If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                            gDB.RollbackTrans
                            Exit Sub
                        End If
                        
                        txtSQL$ = "DELETE FROM arc WHERE ticket_no = '" & Val(grdAir.TextMatrix(i, 4)) + j & "'"
                        If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                            gDB.RollbackTrans
                            Exit Sub
                        End If
                    Next j
                End If
                
                txtSQL$ = "INSERT INTO arc (ticket_no, ticket_code, trip_id, pax_id, issue_date, supplier_id, comm_amount, comm_per, ticket_fare, gross_amount, tax, gst_vat, start_date, pax_name, customer_id, IATA_number, exch_ticket, conj_exch, gst_vat_comm) VALUES ("
                txtSQL$ = txtSQL$ & "'" & grdAir.TextMatrix(i, 4) & "', " & tkt_code & ", " & trip & ", " & pax & ", '" & Format(iss_date, gDateFmt) & "', " & sup & ", " & Val(grdAir.TextMatrix(i, 5)) & ", " & Format(Comm, "0.00") & ", " & Val(grdAir.TextMatrix(i, 6)) & ", " & Val(grdAir.TextMatrix(i, 6)) + Val(grdAir.TextMatrix(i, 7)) & ", " & Val(grdAir.TextMatrix(i, 7)) & ", " & Val(grdAir.TextMatrix(i, 8)) & ", '" & start_date & "', '" & FixQuote(grdAir.TextMatrix(i, 10)) & "', " & cust & ", '" & iata$ & "', '" & exchg$ & "', '" & con_ex$ & "', " & gst_vat_comm & ")"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
                
                If Val(grdAir.TextMatrix(i, 11)) > 1 Then
                    For j = 1 To Val(grdAir.TextMatrix(i, 11)) - 1
                        txtSQL$ = "INSERT INTO arc (ticket_no, ticket_code, trip_id, pax_id, issue_date, supplier_id, comm_amount, comm_per, ticket_fare, gross_amount, tax, gst_vat, start_date, pax_name, customer_id, IATA_number, exch_ticket, conj_exch) VALUES ("
                        txtSQL$ = txtSQL$ & "'" & grdAir.TextMatrix(i, 4) + j & "', " & tkt_code & ", " & trip & ", " & pax & ", '" & Format(iss_date, gDateFmt) & "', " & sup & ", " & Format(0, "0.00") & ", " & Format(0, "0.00") & ", " & Format(0, "0.00") & "," & Format(0, "0.00") & "," & Format(0, "0.00") & "," & Format(0, "0.00") & ", '" & start_date & "', '" & FixQuote(grdAir.TextMatrix(i, 10)) & "', " & cust & ", '" & iata$ & "', '" & exchg$ & "', 'CONJ')"
                        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                            gDB.RollbackTrans
                            Exit Sub
                        End If
                    Next j
                End If
            End If

           'update trip_header set totpayair= totpayair + (gross - comm)
            'for this pull totpayair for trip_id
            If trip <> 0 Then
                txtSQL$ = "UPDATE trip_header SET totpayair = totpayair "
                txtSQL$ = txtSQL$ & " + "
                txtSQL$ = txtSQL$ & " CONVERT(money, " & Val(grdAir.TextMatrix(i, 6)) + Val(grdAir.TextMatrix(i, 7)) - Val(grdAir.TextMatrix(i, 5)) & ")"       'fare+tax-comm
                txtSQL$ = txtSQL$ & " WHERE trip_id=" & trip & ""
                If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
            End If
        Next i
        gDB.CommitTrans
        MsgBox "Data successfully Saved.", vbOKOnly, GetAppTitle
        Unload Me
    Case 4:     'cancel
        Unload Me
        
    End Select
    
End Sub

Private Sub Form_Load()

    Loading = True
    txtItem(1).Text = gAirReference
    txtItem(2).Text = gAirServer
    txtItem(3).Text = gAirServPort
    txtItem(4).Text = gAirServTime

'    btnAdm(2).Enabled = False   'disable save button
'    flemnu(2).Enabled = False
    grdAir.Cols = 13
    grdAir.ColWidth(0) = 0
    grdAir.ColWidth(3) = 500
    grdAir.ColWidth(4) = 1200
    grdAir.ColWidth(9) = 500
    grdAir.ColWidth(10) = 2000
    grdAir.ColWidth(11) = 500
    grdAir.ColWidth(12) = 1200
    
    Loading = False
    
End Sub

Private Sub txt_Change(Index As Integer)

    If Not Loading Then
        btnAdm(0).enabled = True
    End If
    
End Sub

Private Sub txt_KeyPress(Index As Integer, KeyAscii As Integer)
    
    If Index = 0 Then
       'change keystroke to uppercase
        KeyAscii = cv.UCaseAscii(KeyAscii)
    End If

End Sub
