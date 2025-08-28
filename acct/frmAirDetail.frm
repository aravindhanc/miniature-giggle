VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAirDetail 
   Caption         =   "ARC Detail"
   ClientHeight    =   6465
   ClientLeft      =   165
   ClientTop       =   735
   ClientWidth     =   10530
   Icon            =   "frmAirDetail.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6465
   ScaleWidth      =   10530
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraRes 
      Caption         =   "Reservation"
      Height          =   3615
      Left            =   120
      TabIndex        =   11
      Top             =   2640
      Width           =   6975
      Begin VB.CommandButton cmdPax 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   300
         Left            =   6480
         TabIndex        =   19
         Top             =   960
         Width           =   300
      End
      Begin VB.CommandButton cmdCust_Supp 
         Caption         =   "..."
         Height          =   300
         Left            =   6480
         TabIndex        =   16
         Top             =   600
         Width           =   300
      End
      Begin VB.ComboBox cmbPasg 
         Height          =   315
         Left            =   1080
         TabIndex        =   18
         Text            =   "cmbPasg"
         Top             =   960
         Width           =   5295
      End
      Begin VB.TextBox txt 
         Height          =   285
         Index           =   4
         Left            =   1080
         TabIndex        =   23
         Top             =   1680
         Width           =   2655
      End
      Begin VB.TextBox txt 
         Height          =   285
         Index           =   2
         Left            =   1080
         TabIndex        =   13
         Top             =   240
         Width           =   1815
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   315
         Index           =   1
         Left            =   1080
         TabIndex        =   21
         Top             =   1320
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   76742659
         CurrentDate     =   36942
      End
      Begin VB.Label lblTourClass 
         BorderStyle     =   1  'Fixed Single
         ForeColor       =   &H00FF0000&
         Height          =   285
         Left            =   1560
         TabIndex        =   54
         Tag             =   "0"
         Top             =   3120
         Width           =   3495
      End
      Begin VB.Label lblTourMarket 
         BorderStyle     =   1  'Fixed Single
         ForeColor       =   &H00FF0000&
         Height          =   285
         Left            =   1560
         TabIndex        =   53
         Tag             =   "0"
         Top             =   2760
         Width           =   3495
      End
      Begin VB.Label lblPckgType 
         BorderStyle     =   1  'Fixed Single
         ForeColor       =   &H00FF0000&
         Height          =   285
         Left            =   1560
         TabIndex        =   52
         Tag             =   "0"
         Top             =   2400
         Width           =   3495
      End
      Begin VB.Label lblBrand 
         BorderStyle     =   1  'Fixed Single
         ForeColor       =   &H00FF0000&
         Height          =   285
         Left            =   1560
         TabIndex        =   51
         Tag             =   "0"
         Top             =   2040
         Width           =   3495
      End
      Begin VB.Label lbl 
         Caption         =   "Tour Classification"
         Height          =   225
         Index           =   21
         Left            =   120
         TabIndex        =   50
         Top             =   3150
         Width           =   1455
      End
      Begin VB.Label lbl 
         Caption         =   "Tour Market"
         Height          =   225
         Index           =   20
         Left            =   120
         TabIndex        =   49
         Top             =   2790
         Width           =   975
      End
      Begin VB.Label lbl 
         Caption         =   "Package Type"
         Height          =   225
         Index           =   19
         Left            =   120
         TabIndex        =   48
         Top             =   2430
         Width           =   1215
      End
      Begin VB.Label lbl 
         Caption         =   "Brand"
         Height          =   225
         Index           =   18
         Left            =   120
         TabIndex        =   47
         Top             =   2070
         Width           =   615
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&IATA #"
         Height          =   225
         Index           =   16
         Left            =   240
         TabIndex        =   22
         Top             =   1680
         Width           =   735
      End
      Begin VB.Label lblCust_Supp 
         BorderStyle     =   1  'Fixed Single
         ForeColor       =   &H00FF0000&
         Height          =   285
         Left            =   1080
         TabIndex        =   15
         Top             =   600
         Width           =   5295
      End
      Begin VB.Label lbl 
         Caption         =   "Start &Date"
         Height          =   225
         Index           =   7
         Left            =   240
         TabIndex        =   20
         Top             =   1320
         Width           =   855
      End
      Begin VB.Label lbl 
         Caption         =   "Passen&ger"
         Height          =   225
         Index           =   6
         Left            =   240
         TabIndex        =   17
         Top             =   960
         Width           =   855
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "C&ustomer"
         Height          =   225
         Index           =   5
         Left            =   240
         TabIndex        =   14
         Top             =   600
         Width           =   735
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Res #"
         Height          =   225
         Index           =   4
         Left            =   240
         TabIndex        =   12
         Top             =   240
         Width           =   735
      End
   End
   Begin VB.CommandButton cmd 
      Caption         =   "&Cancel"
      Height          =   375
      Index           =   2
      Left            =   9000
      TabIndex        =   43
      Top             =   5760
      Width           =   1215
   End
   Begin VB.CommandButton cmd 
      Caption         =   "&Save"
      Height          =   375
      Index           =   0
      Left            =   7320
      TabIndex        =   42
      Top             =   5760
      Width           =   1215
   End
   Begin VB.Frame fraTick 
      Caption         =   "Ticket Details"
      Height          =   2415
      Left            =   120
      TabIndex        =   45
      Top             =   120
      Width           =   6975
      Begin VB.OptionButton opt 
         Caption         =   "Exchange Ticket"
         Height          =   255
         Index           =   2
         Left            =   480
         TabIndex        =   5
         Top             =   1200
         Width           =   1695
      End
      Begin VB.OptionButton opt 
         Caption         =   "Conjunction Ticket"
         Height          =   255
         Index           =   1
         Left            =   2400
         TabIndex        =   4
         Top             =   960
         Width           =   1815
      End
      Begin VB.OptionButton opt 
         Caption         =   "Standard Ticket"
         Height          =   255
         Index           =   0
         Left            =   480
         TabIndex        =   3
         Top             =   960
         Value           =   -1  'True
         Width           =   1695
      End
      Begin VB.TextBox txt 
         Height          =   285
         Index           =   5
         Left            =   2400
         MaxLength       =   10
         TabIndex        =   6
         Top             =   1200
         Width           =   3255
      End
      Begin VB.TextBox txt 
         Height          =   285
         Index           =   0
         Left            =   1080
         MaxLength       =   30
         TabIndex        =   0
         Top             =   240
         Width           =   2895
      End
      Begin VB.ComboBox cmbTickCode 
         Height          =   315
         Left            =   1080
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   600
         Width           =   4695
      End
      Begin VB.ComboBox cmbAirLine 
         Height          =   315
         Left            =   1080
         Style           =   2  'Dropdown List
         TabIndex        =   10
         Top             =   1920
         Width           =   4575
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   315
         Index           =   0
         Left            =   1080
         TabIndex        =   8
         Top             =   1560
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   76742659
         CurrentDate     =   36942
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Tic&ket #"
         Height          =   225
         Index           =   0
         Left            =   240
         TabIndex        =   46
         Top             =   240
         Width           =   735
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Ticket &Type"
         Height          =   225
         Index           =   1
         Left            =   120
         TabIndex        =   1
         Top             =   600
         Width           =   855
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Issue  Date"
         Height          =   225
         Index           =   2
         Left            =   120
         TabIndex        =   7
         Top             =   1560
         Width           =   855
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Airline"
         Height          =   225
         Index           =   3
         Left            =   240
         TabIndex        =   9
         Top             =   1920
         Width           =   735
      End
   End
   Begin VB.Frame fraPrice 
      Caption         =   "Price"
      Height          =   3615
      Left            =   7200
      TabIndex        =   44
      Top             =   120
      Width           =   3135
      Begin VB.TextBox txtPrice 
         Alignment       =   1  'Right Justify
         Enabled         =   0   'False
         Height          =   285
         Index           =   8
         Left            =   1680
         TabIndex        =   33
         Text            =   "0.00"
         Top             =   3120
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.TextBox txtPrice 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   2
         Left            =   1680
         TabIndex        =   30
         Text            =   "0"
         Top             =   2040
         Width           =   1335
      End
      Begin VB.TextBox txtPrice 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   6
         Left            =   1680
         TabIndex        =   28
         Text            =   "0.00"
         Top             =   1320
         Width           =   1335
      End
      Begin VB.TextBox txtPrice 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   7
         Left            =   1680
         TabIndex        =   31
         Text            =   "0.00"
         Top             =   2400
         Width           =   1335
      End
      Begin VB.TextBox txtPrice 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   5
         Left            =   1680
         TabIndex        =   26
         Text            =   "0.00"
         Top             =   600
         Width           =   1335
      End
      Begin VB.TextBox txtPrice 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   4
         Left            =   1680
         TabIndex        =   32
         Text            =   "0"
         Top             =   2760
         Width           =   1335
      End
      Begin VB.TextBox txtPrice 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   3
         Left            =   1680
         TabIndex        =   29
         Text            =   "0.00"
         Top             =   1680
         Width           =   1335
      End
      Begin VB.TextBox txtPrice 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   1
         Left            =   1680
         TabIndex        =   27
         Text            =   "0.00"
         Top             =   960
         Width           =   1335
      End
      Begin VB.TextBox txtPrice 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   0
         Left            =   1680
         TabIndex        =   25
         Text            =   "0.00"
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label lbl 
         Caption         =   "Refund &Penalty$:"
         Height          =   345
         Index           =   17
         Left            =   360
         TabIndex        =   41
         Top             =   3120
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "GST/VAT (Comm)$:"
         Height          =   225
         Index           =   15
         Left            =   120
         TabIndex        =   40
         Top             =   2400
         Width           =   1455
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&GST/VAT(fare)$:"
         Height          =   225
         Index           =   14
         Left            =   120
         TabIndex        =   39
         Top             =   1320
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Ta&x$:"
         Height          =   225
         Index           =   13
         Left            =   600
         TabIndex        =   34
         Top             =   600
         Width           =   855
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Comm &Over$:"
         Height          =   225
         Index           =   12
         Left            =   600
         TabIndex        =   38
         Top             =   2760
         Width           =   975
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Co&mm $:"
         Height          =   225
         Index           =   11
         Left            =   600
         TabIndex        =   36
         Top             =   1680
         Width           =   855
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "C&omm %:"
         Height          =   225
         Index           =   10
         Left            =   480
         TabIndex        =   37
         Top             =   2040
         Width           =   975
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Fare$:"
         Height          =   225
         Index           =   8
         Left            =   600
         TabIndex        =   24
         Top             =   240
         Width           =   855
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "G&ross$:"
         Height          =   225
         Index           =   9
         Left            =   720
         TabIndex        =   35
         Top             =   960
         Width           =   735
      End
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
         Caption         =   "&Cancel"
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu optmnu 
         Caption         =   "Calculate Comm$"
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "Calculate Comm %"
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "Calculate a &Refund Due"
         Enabled         =   0   'False
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmAirDetail"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Integer
Dim OldTotPayAir As Currency
Dim OldTrip_id As Long
Dim txtSQL As String
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub cmbTickCode_Click()
Dim i As Integer

    Select Case cmbTickCode.ItemData(cmbTickCode.ListIndex)
    Case 3, 11:     'Cash Refund or Credit Card Refund
        lbl(17).Visible = True
        optmnu(2).enabled = True
        txtPrice(8).Visible = True
        txtPrice(8).enabled = True
        txtPrice(8).SetFocus
        txtPrice(8).Text = "0.00"
    Case 12:        'Voided Tickets
        If Loading Then Exit Sub
        For i = 0 To 7
            txtPrice(i).Text = "0"
        Next i
        
    Case Else
        lbl(17).Visible = False
        optmnu(2).enabled = False
        txtPrice(8).Visible = False
        txtPrice(8).enabled = False
    End Select
      
End Sub

Private Sub cmd_Click(Index As Integer)
    flemnu_Click (Index)
End Sub


Private Sub cmdCust_Supp_Click()
Dim s_id As String
Dim tmpChange As Integer

    tmpChange = gCHANGE
    gCHANGE = False
    lblCust_Supp.Caption = ""
    LoadVBForm frmFindRef
    frmFindRef.Show vbModal
    If gCHANGE = True Then
        If frmFindRef.optRef(0).Value = True Then   'Customer
            If Val(frmFindRef.Tag) > 0 Then
                txtSQL = "Select customer_id, name FROM customer "
                txtSQL = txtSQL & " WHERE customer_id = " & Val(frmFindRef.Tag)
                If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
                    cmdCust_Supp.Tag = "C"
                    lblCust_Supp.Visible = True
                    lblCust_Supp.Caption = Format(RECSET(0)("name"))
                    lblCust_Supp.Tag = RECSET(0)("customer_id")
                End If
                cmdCust_Supp.Tag = "C"
            End If
        Else    'Supplier
            If Val(frmFindRef.Tag) > 0 Then
                txtSQL = "Select supplier_id, name FROM supplier "
                txtSQL = txtSQL & " WHERE supplier_id = " & Val(frmFindRef.Tag)
                If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
                    lblCust_Supp.Visible = True
                    cmdCust_Supp.Tag = "S"
                    lblCust_Supp.Caption = RECSET(0)("name")
                    lblCust_Supp.Tag = RECSET(0)("supplier_id")
                End If
                cmdCust_Supp.Tag = "S"
            End If
        End If
        Unload frmFindRef
        Set frmFindRef = Nothing
    End If

    If lblCust_Supp.Caption <> "" Then
        txtSQL = "SELECT customer_id, IATA_number FROM customer "
        txtSQL = txtSQL & " WHERE customer_id = " & Val(lblCust_Supp.Tag)
        If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
            txt(4).Text = RECSET(0)("IATA_number")
        End If
    End If
    gCHANGE = tmpChange
    
End Sub

Private Sub cmdPax_Click()
Dim tmpstr  As String
Dim cib     As New clsInputBox
Dim m       As VbMsgBoxResult

    With cib
        .BoxCaption = "Add Pax Name"
        .BoxPromptText = "Add Pax Name (no more then 50 characters):"
        .BoxDataType = ibxText
        .ShowDataTypeDescription = False
        .UseTextLengthRange = True
        .TextLengthMax = 50
        .TextLengthMin = 0
        .InputBoxValue "", tmpstr, m
    End With
    If m <> vbCancel Then
        If Len(tmpstr) > 0 Then
            cmbPasg.clear
            cmbPasg.AddItem tmpstr
            cmbPasg.ItemData(cmbPasg.NewIndex) = 0
            cmbPasg.ListIndex = 0
        End If
    End If
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim sTicket_no As String
Dim trip As Integer

    Select Case Index
    Case 0:
        If Len(Trim$(txt(0).Text)) <= 0 Then
            MsgBox "You must enter a Ticket Number.", vbOKOnly, GetAppTitle
            Exit Sub
        End If
        
        If Val(Trim$(txt(2).Text)) > 0 And Trim$(txt(2).Text) <> "" Then
            txtSQL = "SELECT trip_id FROM trip_header WHERE trip_id= " & Val(Trim$(txt(2).Text))
            If ATTEMPT(0, QUERY, txtSQL, True) <= 0 Then
                MsgBox "This Res # does not exist in the Database.  Please check ", vbOKOnly, GetAppTitle
                txt(2).SetFocus
                Exit Sub
            End If
        End If
        If Not IsNumeric(Trim$(txtPrice(0).Text)) Then
            MsgBox "Invalid Fare", vbOKOnly, GetAppTitle
            txtPrice(0).SetFocus
            Exit Sub
        End If
        If Not IsNumeric(Trim$(txtPrice(5).Text)) Then
            MsgBox "Invalid Tax", vbOKOnly, GetAppTitle
            txtPrice(5).SetFocus
            Exit Sub
        End If
        If Not IsNumeric(Trim$(txtPrice(1).Text)) Then
            MsgBox "Invalid Gross", vbOKOnly, GetAppTitle
            txtPrice(1).SetFocus
            Exit Sub
        End If
        If Not IsNumeric(Trim$(txtPrice(3).Text)) Then
            MsgBox "Invalid Comm", vbOKOnly, GetAppTitle
            txtPrice(3).SetFocus
            Exit Sub
        End If
        sTicket_no = Trim$(txt(0).Text)
        
        gDB.BeginTrans
        If Not gMODIFY Then 'add
            If Len(Trim$(txt(0).Text)) > 0 Then
                If Len(Trim$(cmbTickCode.Text)) > 0 Then
                    If cmbTickCode.ItemData(cmbTickCode.ListIndex) = 3 Or cmbTickCode.ItemData(cmbTickCode.ListIndex) = 11 Then
                        sTicket_no = Trim$(txt(0).Text) & "R"
                    End If
                    txtSQL = "INSERT INTO arc (ticket_no, ticket_code, trip_id, pax_id, issue_date, supplier_id, ticket_fare, gross_amount, comm_per, comm_amount, comm_override, tax, gst_vat, gst_vat_comm, start_date, pax_name, customer_id, brand_id, pckg_type, tour_market_id, tour_classification_id, exch_ticket, conj_exch) VALUES "
                    txtSQL = txtSQL & "('" & sTicket_no & "', "
                    txtSQL = txtSQL & "" & cmbTickCode.ItemData(cmbTickCode.ListIndex) & " ,"
                    txtSQL = txtSQL & "" & Val(Trim$(txt(2).Text)) & ", "
                    If cmbPasg.ListIndex > -1 Then 'If Pax exist then use pax_id as list.index
                        txtSQL = txtSQL & "" & cmbPasg.ItemData(cmbPasg.ListIndex) & ","
                    Else ' Set pax_id = 0
                        txtSQL = txtSQL & "0, "
                    End If
                    txtSQL = txtSQL & " '" & dtPick(0).Value & "', "
                    txtSQL = txtSQL & "" & cmbAirLine.ItemData(cmbAirLine.ListIndex) & ", "
                    txtSQL = txtSQL & " convert(Money, '" & txtPrice(0).Text & "') ,"
                    txtSQL = txtSQL & "  convert(Money, '" & txtPrice(1).Text & "'),"
                    txtSQL = txtSQL & Val(Trim$(txtPrice(2).Text)) & ","
                    txtSQL = txtSQL & " convert(Money, '" & txtPrice(3).Text & "'),"
                    txtSQL = txtSQL & "'" & Trim$(txtPrice(4).Text) & "',"
                    txtSQL = txtSQL & " convert(Money, '" & txtPrice(5).Text & "') ,"
                    txtSQL = txtSQL & " convert(Money, '" & txtPrice(6).Text & "'),"
                    txtSQL = txtSQL & " convert(Money, '" & txtPrice(7).Text & "'),"
                    txtSQL = txtSQL & "'" & dtPick(1).Value & "',"
                    txtSQL = txtSQL & "'" & FixQuote(Trim$(cmbPasg.Text)) & "', "
                    txtSQL = txtSQL & " '" & lblCust_Supp.Tag & "', "
                    txtSQL = txtSQL & lblBrand.Tag & ", "
                    txtSQL = txtSQL & lblPckgType.Tag & ", "
                    txtSQL = txtSQL & lblTourMarket.Tag & ", "
                    txtSQL = txtSQL & lblTourClass.Tag & ", "
                    If opt(1).Value = True Then     'Conjunction
                        txtSQL = txtSQL & " '', 'CONJ'"
                    ElseIf opt(2).Value = True Then     'Exchange
                        txtSQL = txtSQL & " '" & txt(5).Text & "', 'EX'"
                    Else
                        txtSQL = txtSQL & " '', ''"
                    End If
                    txtSQL = txtSQL & ")"
                    If ATTEMPT(0, TRANSACTION, txtSQL, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                End If
            End If
        ElseIf gMODIFY Then 'modify
            txtSQL = "UPDATE arc SET ticket_no = '" & Trim$(txt(0).Text) & "', "
            txtSQL = txtSQL & "ticket_code = " & cmbTickCode.ItemData(cmbTickCode.ListIndex) & ","
            txtSQL = txtSQL & "trip_id = " & Trim$(txt(2).Text) & ","
            If cmbPasg.ListIndex > -1 Then 'If Pax exist then use pax_id as list.index
                txtSQL = txtSQL & "pax_id = " & cmbPasg.ItemData(cmbPasg.ListIndex) & ","
            Else ' Set pax_id = 0
                txtSQL = txtSQL & "pax_id = 0, "
            End If
            txtSQL = txtSQL & "pax_name = '" & FixQuote(cmbPasg.Text) & "',"
            txtSQL = txtSQL & "issue_date = '" & dtPick(0).Value & "',"
            txtSQL = txtSQL & "supplier_id = " & cmbAirLine.ItemData(cmbAirLine.ListIndex) & ","
            txtSQL = txtSQL & "ticket_fare = convert(Money, '" & txtPrice(0).Text & "') ,"
            txtSQL = txtSQL & "gross_amount = convert(Money, '" & txtPrice(1).Text & "') ,"
            txtSQL = txtSQL & "comm_per = " & Val(Trim$(txtPrice(2).Text)) & ","
            txtSQL = txtSQL & "comm_amount = convert(Money, '" & txtPrice(3).Text & "') ,"
            txtSQL = txtSQL & "comm_override = '" & Trim$(txtPrice(4).Text) & "',"
            txtSQL = txtSQL & "tax = convert(Money, '" & txtPrice(5).Text & "') ,"
            txtSQL = txtSQL & "gst_vat = convert(Money, '" & txtPrice(6).Text & "') ,"
            txtSQL = txtSQL & "gst_vat_comm = convert(Money, '" & txtPrice(7).Text & "') ,"
            txtSQL = txtSQL & "start_Date = '" & dtPick(1).Value & "',"
            txtSQL = txtSQL & "customer_id = " & lblCust_Supp.Tag & ", "
            txtSQL = txtSQL & "IATA_number = '" & txt(4).Text & "', "
            txtSQL = txtSQL & "brand_id = " & lblBrand.Tag & ", "
            txtSQL = txtSQL & "pckg_type = " & lblPckgType.Tag & ", "
            txtSQL = txtSQL & "tour_market_id = " & lblTourMarket.Tag & ", "
            txtSQL = txtSQL & "tour_classification_id = " & lblTourClass.Tag & ""
            If opt(1).Value = True Then     'Conjunction
                txtSQL = txtSQL & " , conj_exch = 'CONJ'"
            ElseIf opt(2).Value = True Then     'Exchange
                txtSQL = txtSQL & " ,exch_ticket = '" & txt(5).Text & "', conj_exch = 'EX'"
            ElseIf opt(0).Value = True Then
                txtSQL = txtSQL & " ,exch_ticket = '', conj_exch = ''" 'iv
            End If
            txtSQL = txtSQL & " WHERE ticket_no = '" & Me.Tag & "'"
            If ATTEMPT(0, TRANSACTION, txtSQL, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
            txtSQL = "UPDATE trip_header SET totpayair = totPayAir - (CONVERT(money,'" & OldTotPayAir & "')) WHERE trip_id = " & OldTrip_id
            If ATTEMPT(0, TRANSACTION, txtSQL, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
        End If
        
        '////////////
        If Val(Trim$(txt(2).Text)) > 0 Then
            'update trip_header set totpayair= totpayair + (gross - comm)
            txtSQL = "UPDATE trip_header SET totpayair = totPayAir + (Convert(Money, '" & Val(txtPrice(1).Text) - Val(txtPrice(3).Text) & "')) WHERE trip_id = " & Trim$(txt(2).Text)
            If ATTEMPT(0, TRANSACTION, txtSQL, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
        End If
        gDB.CommitTrans
        gCHANGE = True
        
        frmAir.txtFind.Tag = sTicket_no
        Me.Hide
     
    Case 1: 'dash
    Case 2: 'cancel
        txt(0).Tag = Trim$(txt(0).Text)
        Unload Me
        
    End Select
End Sub

Private Sub Form_Activate()
Dim sPax As Integer

    If Loading Then
        sPax = Val(cmbPasg.Tag)
        Call ChooseItem(cmbTickCode, CInt(cmbTickCode.Tag))
        Call ChooseText_wDash(cmbAirLine, cmbAirLine.Tag)
        If gMODIFY Then
            txtSQL = "SELECT ticket_no,ticket_code,trip_id,pax_id,issue_date,supplier_id,"
            txtSQL = txtSQL & " ticket_fare,gross_amount,comm_per,comm_amount,comm_override,"
            txtSQL = txtSQL & " tax,gst_vat,gst_vat_comm,start_date,pax_name,customer_id,IATA_number, exch_ticket, conj_exch, "
            txtSQL = txtSQL & " brand_id, isnull(lookup1.description, '') as brand_desc,"
            txtSQL = txtSQL & " pckg_type, isnull(lookup2.description, '') as pckg_type_desc,"
            txtSQL = txtSQL & " tour_market_id, isnull(lookup3.description, '') as tour_market_desc,"
            txtSQL = txtSQL & " tour_classification_id, isnull(lookup4.description, '') as tour_class_desc"
            txtSQL = txtSQL & " FROM arc "
            txtSQL = txtSQL & " left join lookup as lookup1 on ARC.brand_id = lookup1.id"
            txtSQL = txtSQL & " left join lookup as lookup2 on ARC.pckg_type = lookup2.id"
            txtSQL = txtSQL & " left join lookup as lookup3 on ARC.tour_market_id = lookup3.id"
            txtSQL = txtSQL & " left join lookup as lookup4 on ARC.tour_classification_id = lookup4.id"
            txtSQL = txtSQL & " WHERE ticket_no= '" & Me.Tag & "'"
            txtSQL = txtSQL & " and lookup1.type = 'BRAND TYPE'"
            txtSQL = txtSQL & " and lookup2.type = 'PACKAGE TYPE'"
            txtSQL = txtSQL & " and lookup3.type = 'TOUR MARKET TYPE'"
            txtSQL = txtSQL & " and lookup4.type = 'TOUR CLASSIFICATION TYPE'"
            If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
                OldTrip_id = RECSET(0)("trip_id")
                OldTotPayAir = Val(RECSET(0)("gross_amount")) - Val(RECSET(0)("comm_amount"))
            
                frmAirDetail.txt(0).Text = RECSET(0)("ticket_no")
                Call ChooseItem(frmAirDetail.cmbTickCode, RECSET(0)("ticket_code"))
                If RECSET(0)("conj_exch") = "CONJ" Then
                    opt(1).Value = True
                ElseIf RECSET(0)("conj_exch") = "EX" Then
                    opt(2).Value = True
                    txt(5).Text = RECSET(0)("exch_ticket")
                End If
                dtPick(0).Value = RECSET(0)("issue_date")
                Call ChooseItem(frmAirDetail.cmbAirLine, RECSET(0)("supplier_id"))
                
                frmAirDetail.txt(2).Text = RECSET(0)("trip_id")
                Call txt_LostFocus(2)
                
                If sPax > 0 Then
                    sPax = RECSET(0)("pax_id")
                    Call ChooseItem(cmbPasg, sPax)
                Else
                    cmbPasg.AddItem RECSET(0)("pax_name")
                    cmbPasg.ItemData(cmbPasg.NewIndex) = RECSET(0)("pax_id")
                    cmbPasg.ListIndex = cmbPasg.NewIndex
                End If
                
                If Not vb6IsNull(RECSET(0)("start_date")) Then
                    frmAirDetail.dtPick(1).Value = Format(RECSET(0)("start_date"), gDateFmt)
                End If
                If Not vb6IsNull(RECSET(0)("IATA_number")) Then
                    frmAirDetail.txt(4).Text = RECSET(0)("IATA_number")
                End If
                If Not vb6IsNull(RECSET(0)("ticket_fare")) Then
                    frmAirDetail.txtPrice(0).Text = Format(RECSET(0)("ticket_fare"), "###0.00;-###0.00")
                End If
                If Not vb6IsNull(RECSET(0)("gross_amount")) Then
                    frmAirDetail.txtPrice(1).Text = Format(RECSET(0)("gross_amount"), "###0.00;-###0.00")
                End If
                If Not vb6IsNull(RECSET(0)("comm_per")) Then
                    frmAirDetail.txtPrice(2).Text = RECSET(0)("comm_per") '* 100
                End If
                If Not vb6IsNull(RECSET(0)("comm_amount")) Then
                    frmAirDetail.txtPrice(3).Text = Format(RECSET(0)("comm_amount"), "###0.00;-###0.00")
                End If
                If Not vb6IsNull(RECSET(0)("comm_override")) Then
                    frmAirDetail.txtPrice(4).Text = RECSET(0)("comm_override")
                End If
                If Not vb6IsNull(RECSET(0)("tax")) Then
                    frmAirDetail.txtPrice(5).Text = Format(RECSET(0)("tax"), "###0.00;-###0.00")
                End If
                If Not vb6IsNull(RECSET(0)("gst_vat")) Then
                    frmAirDetail.txtPrice(6).Text = Format(RECSET(0)("gst_vat"), "###0.00;-###0.00")
                End If
                If Not vb6IsNull(RECSET(0)("gst_vat_comm")) Then
                    frmAirDetail.txtPrice(7).Text = Format(RECSET(0)("gst_vat_comm"), "###0.00;-###0.00")
                End If
                If Not vb6IsNull(RECSET(0)("brand_id")) Then
                    frmAirDetail.lblBrand.Caption = RECSET(0)("brand_desc")
                    frmAirDetail.lblBrand.Tag = RECSET(0)("brand_id")
                Else
                    frmAirDetail.lblBrand.Caption = ""
                    frmAirDetail.lblBrand.Tag = 0
                End If
                If Not vb6IsNull(RECSET(0)("pckg_type")) Then
                    frmAirDetail.lblPckgType.Caption = RECSET(0)("pckg_type_desc")
                    frmAirDetail.lblPckgType.Tag = RECSET(0)("pckg_type")
                Else
                    frmAirDetail.lblPckgType.Caption = ""
                    frmAirDetail.lblPckgType.Tag = 0
                End If
                If Not vb6IsNull(RECSET(0)("tour_market_id")) Then
                    frmAirDetail.lblTourMarket.Caption = RECSET(0)("tour_market_desc")
                    frmAirDetail.lblTourMarket.Tag = RECSET(0)("tour_market_id")
                Else
                    frmAirDetail.lblTourMarket.Caption = ""
                    frmAirDetail.lblTourMarket.Tag = 0
                End If
                If Not vb6IsNull(RECSET(0)("tour_classification_id")) Then
                    frmAirDetail.lblTourClass.Caption = RECSET(0)("tour_class_desc")
                    frmAirDetail.lblTourClass.Tag = RECSET(0)("tour_classification_id")
                Else
                    frmAirDetail.lblTourClass.Caption = ""
                    frmAirDetail.lblTourClass.Tag = 0
                End If
                
                txtSQL = "SELECT customer_id, name from customer WHERE customer_id=" & RECSET(0)("customer_id") & ""
                If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
                    lblCust_Supp.Tag = RECSET(0)("customer_id")
                    frmAirDetail.lblCust_Supp.Caption = RECSET(0)("name")
                Else
                    lblCust_Supp.Tag = 0
                End If
            End If
        End If
        Loading = False
    End If
    
End Sub

Private Sub Form_Load()

    Loading = True
    
    gCHANGE = False
    cmbPasg.clear
    txt(0).Text = ""
    
    frmAirDetail.Caption = "Air Ticket Details"
    txtSQL = "SELECT supplier_air.supplier_id, airline_code + ' - ' + name "
    txtSQL = txtSQL & " FROM supplier_air"
    txtSQL = txtSQL & " INNER JOIN supplier ON (supplier_air.supplier_id = supplier.supplier_id)"
    txtSQL = txtSQL & " ORDER BY airline_code"
    Call LoadBox(cmbAirLine, txtSQL, 0)
    
    With cmbTickCode
        .AddItem "Hand Written Ticket-Cash Sale"
        .ItemData(cmbTickCode.NewIndex) = 1
        .AddItem "Machine Ticket-Cash Sale"
        .ItemData(cmbTickCode.NewIndex) = 2
        .AddItem "Cash Refund"
        .ItemData(cmbTickCode.NewIndex) = 3
        .AddItem "Debit Memo"
        .ItemData(cmbTickCode.NewIndex) = 4
        .AddItem "Recall Commission"
        .ItemData(cmbTickCode.NewIndex) = 5
        .AddItem "Credit Memo"
        .ItemData(cmbTickCode.NewIndex) = 6
        .AddItem "Transmission Recap"
        .ItemData(cmbTickCode.NewIndex) = 7
        .AddItem "Automated Deduction"
        .ItemData(cmbTickCode.NewIndex) = 8
        .AddItem "MCO"
        .ItemData(cmbTickCode.NewIndex) = 9
        .AddItem "Credit Card Sale"
        .ItemData(cmbTickCode.NewIndex) = 10
        .AddItem "Credit Card Refund"
        .ItemData(cmbTickCode.NewIndex) = 11
        .AddItem "Voided Ticket"
        .ItemData(cmbTickCode.NewIndex) = 12
        .ListIndex = 0
    
    End With
    txt(5).enabled = False
    
    Call InitForm(Me)
    
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    frmAir.txtFind.Tag = Trim$(txt(0).Text)
    frmAir.dtPick(0).Tag = cmbAirLine.ListIndex
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub opt_Click(Index As Integer)

    If Index = 2 Then
        txt(5).enabled = True
        txt(5).SetFocus
    Else
        txt(5).enabled = False
    End If
    
End Sub

Private Sub optmnu_Click(Index As Integer)
Dim sstr As String
Dim dRes As Double
    Select Case Index
        Case 0: 'calculate comm$ on fare
            If Val(txtPrice(0).Text) Or Val(txtPrice(2).Text) <> 0 Then
                dRes = Val(Trim$(txtPrice(2).Text)) * Val(Trim$(txtPrice(0).Text)) / 100
                txtPrice(3).Text = Format(dRes, "###0.00;-###0.00")
            End If
        Case 1: 'calculate comm% on fare
            If Val(txtPrice(0).Text) Or Val(txtPrice(3).Text) <> 0 Then
                dRes = Val(Trim$(txtPrice(3).Text)) * 100 / Val(Trim$(txtPrice(0).Text))
                txtPrice(2).Text = Format(dRes, "###0.00;-###0.00")
            End If
        Case 2: 'calculate refund due
            sstr = Val(Trim$(txtPrice(1).Text)) - Val(Trim$(txtPrice(8).Text))
            txtPrice(1).Text = Format(sstr * -1, "0.00")
            txtPrice(5).Text = Format(Val(txtPrice(5).Text) * -1, "0.00")
            txtPrice(3).Text = Format(Val(txtPrice(3).Text) * -1, "0.00")
            txtPrice(0).Text = Format(Val(txtPrice(0).Text) * -1, "0.00")
    End Select
End Sub

Private Sub txt_LostFocus(Index As Integer)

If Index = 2 Then
    If IsNumeric(txt(2).Text) = True Then
        txtSQL = "SELECT pax_id, first_name + '  ' + last_name FROM pax_list "
        txtSQL = txtSQL & " WHERE trip_id = " & Val(txt(2).Text)
        Call LoadBox(cmbPasg, txtSQL, 0)
        
        txtSQL = "SELECT customer_id, IATA_Number, name, start_date FROM trip_header_acct_view WHERE trip_id = " & txt(2).Text
        If ATTEMPT(4, QUERY, txtSQL, True) > 0 Then
           cmdCust_Supp.Tag = "C"
           lblCust_Supp.Visible = True
           lblCust_Supp.Caption = RECSET(4)("name")
           lblCust_Supp.Tag = RECSET(4)("customer_id")
           txt(4).Text = RECSET(4)("IATA_number")
           dtPick(1).Value = RECSET(4)("start_date")
        End If
        
        'Retrieve branding attributes of reservation
        txtSQL = "SELECT TOP 1 isnull(count(*), 0) as countRecs,"
        txtSQL = txtSQL & " isnull(brand_id, 0) as brand_id,"
        txtSQL = txtSQL & " isnull(lookup1.description, '') as brand_desc,"
        txtSQL = txtSQL & " isnull(pckg_type, 0) as pckg_type,"
        txtSQL = txtSQL & " isnull(lookup2.description, '') as pckg_type_desc,"
        txtSQL = txtSQL & " isnull(tour_market_id, 0) as tour_market_id,"
        txtSQL = txtSQL & " isnull(lookup3.description, '') as tour_market_desc,"
        txtSQL = txtSQL & " isnull(tour_classification_id, 0) as tour_classification_id,"
        txtSQL = txtSQL & " isnull(lookup4.description, '') as tour_class_desc"
        txtSQL = txtSQL & " From fit_trip_detail_supplier"
        txtSQL = txtSQL & " inner join lookup as lookup1 on fit_trip_detail_supplier.brand_id = lookup1.id"
        txtSQL = txtSQL & " inner join lookup as lookup2 on fit_trip_detail_supplier.pckg_type = lookup2.id"
        txtSQL = txtSQL & " inner join lookup as lookup3 on fit_trip_detail_supplier.tour_market_id = lookup3.id"
        txtSQL = txtSQL & " inner join lookup as lookup4 on fit_trip_detail_supplier.tour_classification_id = lookup4.id"
        txtSQL = txtSQL & " Where trip_id = " & Trim(txt(2).Text)
        txtSQL = txtSQL & " and lookup1.type = 'BRAND TYPE' and lookup1.id > 0"
        txtSQL = txtSQL & " and lookup2.type = 'PACKAGE TYPE' and lookup2.id > 0"
        txtSQL = txtSQL & " and lookup3.type = 'TOUR MARKET TYPE' and lookup3.id > 0"
        txtSQL = txtSQL & " and lookup4.type = 'TOUR CLASSIFICATION TYPE' and lookup4.id > 0"
        txtSQL = txtSQL & " GROUP BY brand_id, lookup1.description, pckg_type, lookup2.description, tour_market_id, lookup3.description, tour_classification_id, lookup4.description"
        txtSQL = txtSQL & " ORDER BY count(*) desc"
        If ATTEMPT(4, QUERY, txtSQL, True) > 0 Then
            lblBrand.Caption = RECSET(4)("brand_desc")
            lblBrand.Tag = RECSET(4)("brand_id")
            lblPckgType.Caption = RECSET(4)("pckg_type_desc")
            lblPckgType.Tag = RECSET(4)("pckg_type")
            lblTourMarket.Caption = RECSET(4)("tour_market_desc")
            lblTourMarket.Tag = RECSET(4)("tour_market_id")
            lblTourClass.Caption = RECSET(4)("tour_class_desc")
            lblTourClass.Tag = RECSET(4)("tour_classification_id")
        Else
            lblBrand.Caption = ""
            lblBrand.Tag = 0
            lblPckgType.Caption = ""
            lblPckgType.Tag = 0
            lblTourMarket.Caption = ""
            lblTourMarket.Tag = 0
            lblTourClass.Caption = ""
            lblTourClass.Tag = 0
        End If
    Else
        cmdPax.enabled = True
    End If
'ElseIf Index = 3 Then
' If lblCust_Supp.Caption <> "" Then
'        txtSQL = "SELECT customer_id,IATA_number FROM customer "
'        txtSQL = txtSQL & " WHERE customer_id = " & lblCust_Supp.Tag & ""
'        If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
'        txt(4).Text = RECSET(0)("IATA_number")
'        End If
'End If
End If

End Sub

Private Sub txtPrice_LostFocus(Index As Integer)

    If Index = 0 Or Index = 5 Then  'calculate gross
        txtPrice(1).Text = Val(txtPrice(0).Text) + Val(txtPrice(5).Text)
    End If
    
    If Index = 2 Or Index = 4 Then
        txtPrice(Index).Text = Format(Val(txtPrice(Index).Text), "0.00")

    Else
        txtPrice(Index).Text = Format(Val(txtPrice(Index).Text), "0.00")
    End If
    
End Sub

