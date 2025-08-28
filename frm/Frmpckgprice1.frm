VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmPckgPrice1 
   Caption         =   "Departure Date Prices"
   ClientHeight    =   7155
   ClientLeft      =   1470
   ClientTop       =   1365
   ClientWidth     =   8610
   ClipControls    =   0   'False
   ForeColor       =   &H80000008&
   Icon            =   "Frmpckgprice1.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7155
   ScaleWidth      =   8610
   Tag             =   "Company"
   Begin VB.CheckBox chkRestrictedPrice 
      Caption         =   "Restricted Price?"
      Height          =   255
      Left            =   1320
      TabIndex        =   22
      Top             =   1440
      Width           =   3375
   End
   Begin VB.CheckBox chkTravelTrade 
      Caption         =   "Sell on Travel Trade?"
      Height          =   255
      Left            =   1320
      TabIndex        =   21
      Top             =   1140
      Value           =   1  'Checked
      Width           =   3255
   End
   Begin VB.CheckBox chkConsumerWeb 
      Caption         =   "Sell on Consumer Web?"
      Height          =   255
      Left            =   1320
      TabIndex        =   20
      Top             =   840
      Value           =   1  'Checked
      Width           =   3255
   End
   Begin VB.ComboBox cmbPax 
      Height          =   315
      Left            =   5400
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   480
      Width           =   3015
   End
   Begin VB.ComboBox cmbDate 
      Height          =   315
      Left            =   5400
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   120
      Width           =   3015
   End
   Begin VB.Frame Frame1 
      Caption         =   "Information:"
      Height          =   855
      Left            =   120
      TabIndex        =   8
      Top             =   1680
      Width           =   8295
      Begin VB.TextBox txtItem 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0C0C0&
         BorderStyle     =   0  'None
         ForeColor       =   &H00FF0000&
         Height          =   255
         Index           =   3
         Left            =   5520
         TabIndex        =   19
         TabStop         =   0   'False
         Top             =   480
         Width           =   975
      End
      Begin VB.TextBox txtItem 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0C0C0&
         BorderStyle     =   0  'None
         ForeColor       =   &H00FF0000&
         Height          =   255
         Index           =   2
         Left            =   2760
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   480
         Width           =   975
      End
      Begin VB.TextBox txtItem 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0C0C0&
         BorderStyle     =   0  'None
         ForeColor       =   &H00FF0000&
         Height          =   255
         Index           =   1
         Left            =   5520
         TabIndex        =   18
         TabStop         =   0   'False
         Top             =   240
         Width           =   975
      End
      Begin VB.TextBox txtItem 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0C0C0&
         BorderStyle     =   0  'None
         ForeColor       =   &H00FF0000&
         Height          =   255
         Index           =   0
         Left            =   2760
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   240
         Width           =   975
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Total Air Price:"
         Height          =   255
         Index           =   7
         Left            =   4080
         TabIndex        =   12
         Top             =   480
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Total Air Cost:"
         Height          =   255
         Index           =   6
         Left            =   1440
         TabIndex        =   10
         Top             =   480
         Width           =   1215
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Total Land Price:"
         Height          =   255
         Index           =   5
         Left            =   4080
         TabIndex        =   11
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Total Land Cost:"
         Height          =   255
         Index           =   3
         Left            =   1440
         TabIndex        =   9
         Top             =   240
         Width           =   1215
      End
   End
   Begin VB.ComboBox cmbCurr 
      Height          =   315
      Left            =   1320
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   480
      Width           =   3015
   End
   Begin VB.ComboBox cmbPrice 
      Height          =   315
      Left            =   1320
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   120
      Width           =   3015
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Close"
      Height          =   375
      Index           =   2
      Left            =   7200
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   6720
      Width           =   1215
   End
   Begin MSFlexGridLib.MSFlexGrid grdEdit 
      Height          =   3495
      Left            =   120
      TabIndex        =   14
      Top             =   3120
      Width           =   8415
      _ExtentX        =   14843
      _ExtentY        =   6165
      _Version        =   393216
      AllowUserResizing=   3
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Date(s):"
      Height          =   255
      Index           =   2
      Left            =   4560
      TabIndex        =   4
      Top             =   120
      Width           =   735
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Sale Currency:"
      Height          =   255
      Index           =   8
      Left            =   120
      TabIndex        =   2
      Top             =   480
      Width           =   1095
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Price Plan:"
      Height          =   255
      Index           =   1
      Left            =   360
      TabIndex        =   0
      Top             =   120
      Width           =   855
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Pax Type:"
      Height          =   255
      Index           =   4
      Left            =   4560
      TabIndex        =   6
      Top             =   480
      Width           =   735
   End
   Begin VB.Label lbl 
      Caption         =   "Items Included in Package:"
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   13
      Top             =   2760
      Width           =   2055
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Print"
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
      Caption         =   "&Sort"
      Index           =   1
      Begin VB.Menu srtmnu 
         Caption         =   "&Day of Service"
         Checked         =   -1  'True
         Index           =   0
      End
      Begin VB.Menu srtmnu 
         Caption         =   "&Name"
         Index           =   1
      End
      Begin VB.Menu srtmnu 
         Caption         =   "&Type"
         Index           =   2
      End
      Begin VB.Menu srtmnu 
         Caption         =   "&Item type"
         Index           =   3
      End
   End
End
Attribute VB_Name = "frmPckgPrice1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Loading As Integer
Const DateFmt = "mmm d yyyy"
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub btnsel_Click(Index As Integer)

    flemnu_Click (Index)
    
End Sub

Private Sub cmbCurr_Click()
Dim txtSQL$
    cmbDate.clear
    txtSQL$ = "SELECT DISTINCT start_date, end_date FROM package_price"
    txtSQL$ = txtSQL$ & " WHERE package_id = " & Me.Tag & " AND price_config_id = " & cmbPrice.ItemData(cmbPrice.ListIndex) & " AND sale_curr = '" & mId(Trim$(cmbCurr.Text), 1, 3) & "' ORDER BY start_date"
    If ATTEMPT(4, QUERY, txtSQL$, True) > 0 Then
        'check if date range
        If Format(RECSET(4).fields(0).Value) = Format(RECSET(4).fields(1).Value) Then
            cmbDate.Tag = 1
        Else
            cmbDate.Tag = 2
        End If
        RECSET(4).MoveFirst
        Do Until RECSET(4).EOF
            If cmbDate.Tag = 1 Then
                cmbDate.AddItem Format(RECSET(4).fields(0).Value, gDateFmt)
            Else
                cmbDate.AddItem Format(RECSET(4).fields(0).Value, gDateFmt) & " - " & Format(RECSET(4).fields(1).Value, gDateFmt)
            End If
            RECSET(4).MoveNext
        Loop
        If cmbDate.ListCount > 0 Then
            cmbDate.ListIndex = 0
        End If
    End If
End Sub

Private Sub cmbDate_Click()
Dim txtSQL$

    If cmbDate.ListIndex > -1 Then
        If cmbDate.Tag = 1 Then
            txtSQL$ = "SELECT DISTINCT pax_type, pax_desc FROM package_price_view WHERE package_id = " & Me.Tag & " AND price_config_id = " & cmbPrice.ItemData(cmbPrice.ListIndex) & " AND start_date = CONVERT(datetime, '" & cmbDate.Text & "')"
        Else
            txtSQL$ = "SELECT DISTINCT pax_type, pax_desc FROM package_price_view WHERE package_id = " & Me.Tag & " AND price_config_id = " & cmbPrice.ItemData(cmbPrice.ListIndex) & " AND start_date = CONVERT(datetime, '" & Trim$(Left$(cmbDate.Text, InStr(cmbDate.Text, "-") - 1)) & "') AND end_date = CONVERT(datetime, '" & Trim$(Right$(cmbDate.Text, Len(cmbDate.Text) - InStr(cmbDate.Text, "-") - 1)) & "')"
        End If
        Call LoadBox(cmbPax, txtSQL$, 0)
    End If
    
End Sub

Private Sub cmbPrice_Click()
Dim txtSQL$

    If cmbPrice.ListIndex > -1 Then
        txtSQL$ = "SELECT DISTINCT 0, sale_curr + ' - ' + description FROM curr INNER JOIN package_price ON curr.currency_code = package_price.sale_curr"
        txtSQL$ = txtSQL$ & " WHERE package_id = " & Me.Tag & " AND guest_config_id > 0"
        If ATTEMPT(4, QUERY, txtSQL$, True) > 0 Then
            Call LoadBox(cmbCurr, txtSQL, 0)
        End If
    End If
End Sub


Private Sub flemnu_Click(Index As Integer)

    Select Case Index
    Case 0:     'Print
    
    Case 1:
    
    Case 2:     'Close
        Unload Me
        
    End Select
    
End Sub

Private Sub Form_Activate()
Dim txtSQL$
    
    If Loading Then
        txtSQL$ = "SELECT DISTINCT price_config_id, price_desc FROM package_price WHERE package_id = " & Me.Tag & " AND guest_config_id > 0"
        Call LoadBox(cmbPrice, txtSQL$, 0)
        
        If gOffID <> 1 Then
            chkConsumerWeb.Visible = False
            chkTravelTrade.Visible = False
            chkRestrictedPrice.Visible = False
        Else
            chkConsumerWeb.enabled = False
            chkTravelTrade.enabled = False
            chkRestrictedPrice.enabled = False
        End If
        
    End If
    
    Loading = False
    
End Sub

Private Sub Form_Load()

    Loading = True
    gCHANGE = False
    
    grdEdit.WordWrap = True
    grdEdit.RowHeight(0) = 500
    grdEdit.Cols = 8
    grdEdit.ColWidth(0) = 0
    grdEdit.ColWidth(1) = 2700
    grdEdit.ColAlignment(1) = 0
    grdEdit.ColWidth(2) = 500
    grdEdit.ColWidth(3) = 600
    grdEdit.ColWidth(4) = 1300
    grdEdit.ColWidth(5) = 1500
    grdEdit.ColWidth(6) = 500
    grdEdit.ColWidth(7) = 1000
    grdEdit.FixedCols = 2
    
    txtItem(0).Text = 0
    txtItem(1).Text = 0
                
    Call InitForm(Me)
    
End Sub

Private Sub cmbPax_Click()

    If cmbPax.ListCount < 1 Then Exit Sub
    Call loadPrices(cmbDate.Tag)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub srtmnu_Click(Index As Integer)
Dim i As Integer
    
    For i = 0 To 3   'checks the right item in the sort menu
        If srtmnu(i).checked Then
            srtmnu(i).checked = False
            Exit For
        End If
    Next i

    srtmnu(Index).checked = True
    'load travel leaders
    Call loadPrices(cmbDate.Tag)

    
End Sub

Private Sub txtItem_GotFocus(Index As Integer)
    'select text on focus
    txtItem(Index).SelStart = 0
    txtItem(Index).SelLength = Len(txtItem(Index))
End Sub

Private Sub loadPrices(dateType As Integer)
Dim i As Integer
Dim j As Integer
Dim k As Integer
Dim l As Integer
Dim m As Integer
Dim cnt As Integer
Dim qty As Integer
Dim guest As Integer
Dim prevguest As Integer
Dim txtSQL$, desc$, txtGuest$, txtType$, txtRule$, sSaleCurr$, sBaseCurr$
Dim sendString$, sError$, sResponse$, dayOut$, dayIn$
Dim rcds&
Dim tmpPrice As Currency
Dim itemPrice As Currency
Dim wkendPrice As Currency
Dim minRate As Currency
Dim tmpRate As Currency
Dim cExhcRate As Currency
Dim div_pax As Integer
Dim paxCount As Integer
Dim tmpstr As String
Dim tmpWeek As String
Dim SDate As String
Dim EDate As String
Dim orig As String
Dim Dest As String
Dim strAir As String
Dim oj As Integer
Dim zone As Integer
Dim flag As Integer
Dim airFlag As Integer
Dim wDate As Integer
Dim myObj As Object
Dim dDepDate As Date

    grdEdit.clear
    
    If cmbPrice.ListIndex < 0 Then Exit Sub
    Set myObj = CreateObject("Aclient.AclientC")
    
    grdEdit.TextArray(1) = "Service"
    grdEdit.TextArray(2) = "Day"
    grdEdit.TextArray(3) = "Type"
    grdEdit.TextArray(4) = "Guest Config"
    grdEdit.TextArray(5) = "Item Type"
    grdEdit.TextArray(6) = "Days/Nts"
    grdEdit.TextArray(7) = "Total Cost"
    
    For i = 0 To grdEdit.Cols - 1
        grdEdit.row = 0
        grdEdit.col = i
        grdEdit.CellAlignment = flexAlignLeftCenter
        grdEdit.CellForeColor = QBColor(4)
    Next i
    
    For i = 1 To grdEdit.Rows - 1
        grdEdit.row = i
        grdEdit.col = 0
        grdEdit.CellAlignment = flexAlignRightCenter
        grdEdit.CellForeColor = QBColor(1)
    Next i
    
    Loading = False     'form is loaded and now ready to display
    
    If InStr(1, cmbDate.Text, "-") > 0 Then 'range
        dDepDate = mId(cmbDate, 1, InStr(1, cmbDate.Text, "-") - 1)
    Else
        dDepDate = cmbDate.Text
    End If
        
    flag = 0
    'look if air exists
    txtSQL$ = "SELECT supplier_id FROM package_detail_supplier WHERE package_id = " & Me.Tag & " AND (item_type = 'R' OR item_type = 'D' OR item_type = 'A') AND supplier_type = 9"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        myObj.address = gAirServer
        myObj.Port = gAIRServerPort
        myObj.TimeOut = 60
        flag = 1
    End If
    txtSQL$ = "SELECT guest_config_id, cost, price, air_cost, air_price, sale_curr, price_consumer_web, price_travel_trade, restricted_price FROM package_price"
    txtSQL$ = txtSQL$ & " WHERE package_id = " & Me.Tag & " AND price_config_id = " & cmbPrice.ItemData(cmbPrice.ListIndex) & ""
    txtSQL$ = txtSQL$ & " AND start_date = CONVERT(datetime, '" & dDepDate & "')"
    txtSQL$ = txtSQL$ & " AND pax_type = " & cmbPax.ItemData(cmbPax.ListIndex) & " AND sale_curr = '" & mId(cmbCurr.Text, 1, 3) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        chkConsumerWeb.enabled = True
        chkTravelTrade.enabled = True
        chkRestrictedPrice.enabled = True
        If RECSET(0)("price_consumer_web") = 0 Then
            chkConsumerWeb.Value = vbUnchecked
        Else
            chkConsumerWeb.Value = vbChecked
        End If
        If RECSET(0)("price_travel_trade") = 0 Then
            chkTravelTrade.Value = vbUnchecked
        Else
            chkTravelTrade.Value = vbChecked
        End If
        If RECSET(0)("restricted_price") = 0 Then
            chkRestrictedPrice.Value = vbUnchecked
        Else
            chkRestrictedPrice.Value = vbChecked
        End If
        chkConsumerWeb.enabled = False
        chkTravelTrade.enabled = False
        chkRestrictedPrice.enabled = False
        txtItem(0).Text = Format(RECSET(0)("cost"), "Currency")
        txtItem(1).Text = Format(RECSET(0)("price"), "Currency")
        txtItem(2).Text = Format(RECSET(0)("air_cost"), "Currency")
        txtItem(3).Text = Format(RECSET(0)("air_price"), "Currency")
        sBaseCurr = RECSET(0)("sale_curr")
        guest = RECSET(0)("guest_config_id")
        txtSQL$ = "SELECT no_adult, no_child FROM supplier_guest_config_view WHERE guest_config_id = " & guest
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            paxCount = RECSET(0)("no_adult") + RECSET(0)("no_child")
        End If
        prevguest = guest
    End If

    txtSQL$ = "SELECT start_day, no_days, contract_id, supplier_id, supplier_type, item_desc,"
    txtSQL$ = txtSQL$ & " room_type_id, code1, comments, est_cost, item_type,"
    txtSQL$ = txtSQL$ & " div_pax, flight_no, class, air_detail, link_id, start_dayA, start_dateA,"
    txtSQL$ = txtSQL$ & " end_dateA, description, currency_code, start_time"
    txtSQL$ = txtSQL$ & " FROM lookup INNER JOIN package_detail_supplier_view"
    txtSQL$ = txtSQL$ & " ON lookup.id = package_detail_supplier_view.supplier_type"
    txtSQL$ = txtSQL$ & " WHERE package_id = " & Me.Tag
    txtSQL$ = txtSQL$ & " AND (start_day NOT IN (0, 99) AND start_dayA NOT IN (0, 99))"
    txtSQL$ = txtSQL$ & " AND supplier_type > 0 AND lookup.type = 'CONTRACT TYPE'"
    txtSQL$ = txtSQL$ & " AND (DATEADD(day, start_day - 1, '" & dDepDate & "') BETWEEN start_date AND end_date OR start_date = '1 JAN 1900')"
    
    If srtmnu(0).checked = True Then
        txtSQL$ = txtSQL$ & " ORDER BY start_day, start_time"
    ElseIf srtmnu(1).checked = True Then
        txtSQL$ = txtSQL$ & " ORDER BY name, start_day"
    ElseIf srtmnu(2).checked = True Then
        txtSQL$ = txtSQL$ & " ORDER BY supplier_type, start_day"
    ElseIf srtmnu(3).checked = True Then
        txtSQL$ = txtSQL$ & " ORDER BY item_type, start_day"
    End If
    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
    If rcds& > 0 Then
        'sSaleCurr = RECSET(0)("currency_code")
        cnt = 0
        grdEdit.Rows = grdEdit.FixedRows + rcds&
        txtSQL$ = "SELECT price_rule FROM package_price WHERE package_id = " & Me.Tag & " AND price_config_id = " & cmbPrice.ItemData(cmbPrice.ListIndex) & " AND start_date = CONVERT(datetime, '" & dDepDate & "')"
        If ATTEMPT(1, QUERY, txtSQL, True) > 0 Then
            If vb6IsNull(RECSET(1)("price_rule")) Then
                txtRule$ = ""
            Else
                txtRule$ = RECSET(1)("price_rule")
            End If
        End If

        Do Until RECSET(0).EOF    'Loop through each item
            sSaleCurr = RECSET(0)("currency_code")
            'if item is an air AND required supplement it not included in the price
            'requered supplement is not included in the package price
            If RECSET(0)("supplier_type") = 9 And RECSET(0)("item_type") = "S" Then
                RECSET(0).MoveNext
                If RECSET(0).EOF Then Exit Do
            End If
            
            guest = prevguest
            cnt = cnt + 1
            tmpPrice = 0
            Select Case RECSET(0)("item_type")
            Case "R":
                txtType$ = "Required"
            Case "D":
                txtType$ = "Default Optional"
            Case "O":
                txtType$ = "Optional"
            Case "F":
                txtType$ = "Air Supplement"
            Case "L":
                txtType$ = "Land Supplement"
            Case "S":
                txtType$ = "Req. Supplement"
            Case "A":
                txtType$ = "Add. Supplement"
            End Select
            
            Select Case RECSET(0)("supplier_type")
            Case 1, 10, 12:     'hotel, cruise, rail
                txtSQL$ = "SELECT description FROM supplier_guest_config_view WHERE guest_config_id = " & guest
                If ATTEMPT(1, QUERY, txtSQL, True) > 0 Then
                    txtGuest$ = RECSET(1)("description")
                End If
                desc = RECSET(0)("description")
                
            Case 8:  'FO / Land
                txtSQL$ = "SELECT guest_config_id, description FROM supplier_guest_config_view WHERE guest_config_id = " & guest
                If ATTEMPT(1, QUERY, txtSQL, True) > 0 Then
                    txtGuest$ = RECSET(1)("description")
                End If
                desc = RECSET(0)("description")
                
            Case 9:  'FO / Land
                txtGuest$ = "Per Flight"
                desc = RECSET(0)("comments")    'Show the Air Contract
                
            Case Else:  'Misc
                If RECSET(0)("contract_id") > 0 Then
                    txtSQL$ = "SELECT guest_config_id, description FROM contract_detail, contract WHERE contract_detail.contract_id = contract.contract_id AND contract_detail.contract_id = " & RECSET(0)("contract_id") & " AND supplier_id = " & RECSET(0)("supplier_id")
                    If RECSET(0)("supplier_type") = 5 Then
                        txtSQL$ = txtSQL$ & " AND room_type_id = " & RECSET(0)("room_type_id") & " AND '" & Format(DateAdd("d", RECSET(0)("start_day") + RECSET(0)("no_days") - 1, dDepDate), gDateFmt) & "' BETWEEN contract_detail.start_date AND contract_detail.end_date"
                    Else
                        txtSQL$ = txtSQL$ & " AND room_type_id = " & RECSET(0)("room_type_id") & " AND '" & Format(DateAdd("d", RECSET(0)("start_day") + RECSET(0)("no_days") - 1, dDepDate), gDateFmt) & "' BETWEEN contract_detail.start_date AND contract_detail.end_date"
                    End If
                    If ATTEMPT(3, QUERY, txtSQL, True) > 0 Then
                        desc = RECSET(3)("description")
                        If RECSET(3)("guest_config_id") = 1 Then
                            txtGuest$ = "Per Item"
                            guest = 1
                        Else
                            txtGuest$ = "Per Person"
                            guest = 2
                        End If
                    End If
                Else
                    txtGuest$ = "Per Person"
                    guest = 2
                    desc = Trim$(RECSET(0)("comments"))
                End If
            End Select
        
            tmpPrice = 0
            
            If RECSET(0)("contract_id") > 0 Then
                txtSQL$ = "SELECT DISTINCT guest_config_id, rate_type FROM contract_detail WHERE contract_id = " & RECSET(0)("contract_id") & " AND supplier_id = " & RECSET(0)("supplier_id")
                If ATTEMPT(1, QUERY, txtSQL, True) > 0 Then
                    If RECSET(1)("rate_type") = 1 Then 'daily price
                        minRate = 0
                        tmpRate = 0
                        For j = 0 To RECSET(0)("no_days") - 1
                            cExhcRate = pull_exchange(sBaseCurr, sSaleCurr, Format(DateAdd("d", RECSET(0)("start_day") + j, dDepDate), gDateFmt))
                            'calculate actual date
                            k = Weekday(DateAdd("d", j, dDepDate), vbSunday)
                            If RECSET(0)("supplier_type") = 1 Or RECSET(0)("supplier_type") = 8 Or RECSET(0)("supplier_type") = 10 Or RECSET(0)("supplier_type") = 12 Then
                                'Divisible Pax
                                If InStr(1, txtRule$, "D") > 0 Then
                                    If RECSET(0)("supplier_type") = 8 Then
                                        txtSQL$ = "SELECT price_quantity, cost, wkend_def, wkend_cost, days_of_week, min_config, max_config FROM contract_detail_view1 WHERE contract_id = " & RECSET(0)("contract_id") & " AND supplier_id = " & RECSET(0)("supplier_id") & " AND guest_config_id = " & guest & " AND room_type_id = " & RECSET(0)("room_type_id") & " AND code1 = " & cmbPax.ItemData(cmbPax.ListIndex) & " AND start_date <= CONVERT(datetime, '" & DateAdd("d", RECSET(0)("start_day") - 1 + j, dDepDate) & "') AND end_date >= CONVERT(datetime, '" & DateAdd("d", RECSET(0)("start_day") - 1 + j, dDepDate) & "') AND min_config <= " & RECSET(0)("no_days") & " AND max_config >= " & RECSET(0)("no_days")
                                    Else
                                        txtSQL$ = "SELECT price_quantity, cost, wkend_def, wkend_cost, days_of_week, min_config, max_config FROM contract_detail_view1 WHERE contract_id = " & RECSET(0)("contract_id") & " AND supplier_id = " & RECSET(0)("supplier_id") & " AND guest_config_id = " & guest & " AND room_type_id = " & RECSET(0)("room_type_id") & " AND code1 = " & RECSET(0)("code1") & " AND start_date <= CONVERT(datetime, '" & DateAdd("d", RECSET(0)("start_day") - 1 + j, dDepDate) & "') AND end_date >= CONVERT(datetime, '" & DateAdd("d", RECSET(0)("start_day") - 1 + j, dDepDate) & "') AND price_desc = " & cmbPax.ItemData(cmbPax.ListIndex) & " AND min_config <= " & RECSET(0)("no_days") & " AND max_config >= " & RECSET(0)("no_days")
                                    End If
                                    If ATTEMPT(3, QUERY, txtSQL, True) > 0 Then
                                        itemPrice = 0
                                        Do Until RECSET(3).EOF
                                            If mId(RECSET(3)("days_of_week"), k, 1) <> "-" Then
                                                If mId(RECSET(3)("wkend_def"), k, 1) <> "-" Then
                                                    itemPrice = itemPrice + (RECSET(3)("price_quantity") * RECSET(3)("wkend_cost") / cExhcRate)
                                                    tmpRate = RECSET(3)("price_quantity") * RECSET(3)("wkend_cost") / cExhcRate
                                                Else
                                                    itemPrice = itemPrice + (RECSET(3)("price_quantity") * RECSET(3)("cost") / cExhcRate)
                                                    tmpRate = RECSET(3)("price_quantity") * RECSET(3)("cost") / cExhcRate
                                                End If
                                            Else
                                                minRate = 0
                                                tmpPrice = 0
                                                desc = desc & " - Price Not Found."
                                                Exit For
                                            End If
                                            RECSET(3).MoveNext
                                        Loop
                                        tmpPrice = tmpPrice + (itemPrice / paxCount)
                                        tmpRate = itemPrice / paxCount
                                        If RECSET(0)("supplier_type") = 1 And Left$(RECSET(3)("free_code"), 2) = "FR" Then
                                            If CInt(RECSET(0)("no_days")) >= CInt(mId(Trim$(RECSET(3)("free_code")), 3, 2)) Then
                                                If j = 0 Then
                                                    minRate = tmpRate
                                                Else
                                                    If tmpRate > minRate Then
                                                        minRate = tmpRate
                                                    End If
                                                End If
                                            Else
                                                minRate = 0
                                            End If
                                        Else
                                            minRate = 0
                                        End If
                                    Else
                                        tmpPrice = 0
                                        minRate = 0
                                        desc = desc & " - Price Not Found."
                                    End If
                                Else
                                    If RECSET(0)("supplier_type") = 8 Then
                                        txtSQL$ = "SELECT cost, wkend_def, wkend_cost, days_of_week, free_code FROM contract_detail_view1 WHERE contract_id = " & RECSET(0)("contract_id") & " AND supplier_id = " & RECSET(0)("supplier_id") & " AND guest_config_id = " & guest & " AND room_type_id = " & RECSET(0)("room_type_id") & " AND code1 = " & cmbPax.ItemData(cmbPax.ListIndex) & " AND start_date <= CONVERT(datetime, '" & DateAdd("d", RECSET(0)("start_day") - 1 + j, dDepDate) & "') AND end_date >= CONVERT(datetime, '" & DateAdd("d", RECSET(0)("start_day") - 1 + j, dDepDate) & "') AND min_config <= " & RECSET(0)("no_days") & " AND max_config >= " & RECSET(0)("no_days")
                                    Else
                                        txtSQL$ = "SELECT cost, wkend_def, wkend_cost, days_of_week, free_code FROM contract_detail_view1 WHERE contract_id = " & RECSET(0)("contract_id") & " AND supplier_id = " & RECSET(0)("supplier_id") & " AND guest_config_id = " & guest & " AND room_type_id = " & RECSET(0)("room_type_id") & " AND code1 = " & RECSET(0)("code1") & " AND start_date <= CONVERT(datetime, '" & DateAdd("d", RECSET(0)("start_day") - 1 + j, dDepDate) & "') AND end_date >= CONVERT(datetime, '" & DateAdd("d", RECSET(0)("start_day") - 1 + j, dDepDate) & "') AND price_desc = " & cmbPax.ItemData(cmbPax.ListIndex) & " AND min_config <= " & RECSET(0)("no_days") & " AND max_config >= " & RECSET(0)("no_days")
                                    End If
                                    If ATTEMPT(3, QUERY, txtSQL, True) > 0 Then
                                        If mId(RECSET(3)("days_of_week"), k, 1) <> "-" Then
                                            If mId(RECSET(3)("wkend_def"), k, 1) <> "-" Then
                                                tmpPrice = tmpPrice + (RECSET(3)("wkend_cost") / cExhcRate)
                                                tmpRate = RECSET(3)("wkend_cost") / cExhcRate
                                            Else
                                                tmpPrice = tmpPrice + (RECSET(3)("cost") / cExhcRate)
                                                tmpRate = RECSET(3)("cost") / cExhcRate
                                            End If
                                            If RECSET(0)("supplier_type") = 1 And Left$(RECSET(3)("free_code"), 2) = "FR" And InStr(1, RECSET(3)("free_code"), "P") = 0 Then
                                                If CInt(RECSET(0)("no_days")) >= CInt(mId(Trim$(RECSET(3)("free_code")), 3, 2)) Then
                                                    If j = 0 Then
                                                        minRate = tmpRate
                                                    Else
                                                        If tmpRate > minRate Then
                                                            minRate = tmpRate
                                                        End If
                                                    End If
                                                Else
                                                    minRate = 0
                                                End If
                                            Else
                                                minRate = 0
                                            End If
                                        Else
                                            Exit For
                                        End If
                                    Else
                                        tmpPrice = 0
                                        minRate = 0
                                        desc = desc & " - Price Not Found."
                                        Exit For
                                    End If
                                End If
                            Else
                                div_pax = Val(Format(RECSET(0)("div_pax")))
                                If RECSET(1)("guest_config_id") = 1 Then    'per item
                                    If div_pax > 0 Then
                                        txtSQL$ = "SELECT DISTINCT price_quantity, cost, wkend_def, wkend_cost, days_of_week FROM contract_detail_view1 WHERE contract_id = " & RECSET(0)("contract_id") & " AND supplier_id = " & RECSET(0)("supplier_id") & " AND room_type_id = " & RECSET(0)("room_type_id") & " AND start_date <= CONVERT(datetime, '" & DateAdd("d", RECSET(0)("start_day") - 1 + j, dDepDate) & "') AND end_date >= CONVERT(datetime, '" & DateAdd("d", RECSET(0)("start_day") - 1 + j, dDepDate) & "') AND min_config <= " & div_pax & " AND max_config >= " & div_pax
                                    Else
                                        txtSQL$ = "SELECT DISTINCT price_quantity, cost, wkend_def, wkend_cost, days_of_week FROM contract_detail_view1 WHERE contract_id = " & RECSET(0)("contract_id") & " AND supplier_id = " & RECSET(0)("supplier_id") & " AND room_type_id = " & RECSET(0)("room_type_id") & " AND start_date <= CONVERT(datetime, '" & DateAdd("d", RECSET(0)("start_day") - 1 + j, dDepDate) & "') AND end_date >= CONVERT(datetime, '" & DateAdd("d", RECSET(0)("start_day") - 1 + j, dDepDate) & "') AND min_config <= " & paxCount & " AND max_config >= " & paxCount
                                    End If
                                Else    'per person
                                    txtSQL$ = "SELECT DISTINCT price_quantity, cost, wkend_def, wkend_cost, days_of_week FROM contract_detail_view1 WHERE contract_id = " & RECSET(0)("contract_id") & " AND supplier_id = " & RECSET(0)("supplier_id") & " AND room_type_id = " & RECSET(0)("room_type_id") & " AND code1 = " & cmbPax.ItemData(cmbPax.ListIndex) & " AND start_date <= CONVERT(datetime, '" & DateAdd("d", RECSET(0)("start_day") - 1 + j, dDepDate) & "') AND end_date >= CONVERT(datetime, '" & DateAdd("d", RECSET(0)("start_day") - 1 + j, dDepDate) & "') AND min_config <= " & paxCount & " AND max_config >= " & paxCount
                                End If
                                If ATTEMPT(3, QUERY, txtSQL, True) > 0 Then
                                    Do Until RECSET(3).EOF
                                        If mId(RECSET(3)("days_of_week"), k, 1) <> "-" Then
                                            If mId(RECSET(3)("wkend_def"), k, 1) <> "-" Then
                                                If RECSET(1)("guest_config_id") = 1 Then     'Per Item
                                                    If div_pax > 0 Then
                                                        tmpPrice = tmpPrice + (RECSET(3)("wkend_cost") / cExhcRate) / RECSET(0)("div_pax")
                                                    Else
                                                        tmpPrice = tmpPrice + ((RECSET(3)("wkend_cost")) / cExhcRate) / paxCount
                                                    End If
                                                Else    'Per Person
                                                    tmpPrice = tmpPrice + (RECSET(3)("wkend_cost") / cExhcRate)
                                                End If
                                            Else
                                                If RECSET(1)("guest_config_id") = 1 Then     'Per Item
                                                    If div_pax > 0 Then
                                                        tmpPrice = tmpPrice + (RECSET(3)("cost") / cExhcRate) / RECSET(0)("div_pax")   'Int(Trim$(Left$(lstPax.List(i), 2))) no_pax
                                                    Else
                                                        tmpPrice = tmpPrice + (RECSET(3)("cost") / cExhcRate / paxCount)
                                                    End If
                                                Else    'Per Person
                                                    tmpPrice = tmpPrice + (RECSET(3)("cost") / cExhcRate)
                                                End If
                                            End If
                                        Else
                                            tmpPrice = 0
                                            desc = desc & " - Price Not Found."
                                            Exit For
                                        End If
                                        RECSET(3).MoveNext
                                    Loop
                                Else
                                    If RECSET(1)("guest_config_id") = 1 Then
                                        tmpPrice = 0
                                        desc = desc & " - Price Not Found."
                                        Exit For
                                    Else
                                        If cmbPax.ItemData(cmbPax.ListIndex) > 1 Then
                                            'Should the adult rate be used?
                                            If InStr(1, txtRule$, "A") > 0 Then
                                                'Use adult rate (code1 = 1)
                                                txtSQL$ = "SELECT DISTINCT price_quantity, cost, wkend_def, wkend_cost, days_of_week, guest_config_id, rate_type FROM contract_detail_view1 WHERE contract_id = " & RECSET(0)("contract_id") & " AND supplier_id = " & RECSET(0)("supplier_id") & " AND room_type_id = " & RECSET(0)("room_type_id") & " AND code1 = 1 AND start_date <= CONVERT(datetime, '" & DateAdd("d", RECSET(0)("start_day") - 1 + j, dDepDate) & "') AND end_date >= CONVERT(datetime, '" & DateAdd("d", RECSET(0)("start_day") - 1 + j, dDepDate) & "') AND min_config <= " & paxCount & " AND max_config >= " & paxCount
                                                If ATTEMPT(2, QUERY, txtSQL, True) > 0 Then
                                                    Do Until RECSET(2).EOF
                                                        k = Weekday(DateAdd("d", RECSET(0)("start_day") - 1 + j, dDepDate), vbSunday)
                                                        If mId(RECSET(2)("days_of_week"), k, 1) <> "-" Then
                                                            If mId(RECSET(2)("wkend_def"), k, 1) <> "-" Then
                                                                tmpPrice = tmpPrice + (RECSET(2)("wkend_cost") / cExhcRate) * RECSET(0)("no_days")
                                                            Else
                                                                tmpPrice = tmpPrice + (RECSET(2)("cost") / cExhcRate) * RECSET(0)("no_days")
                                                            End If
                                                        Else
                                                            tmpPrice = 0
                                                            desc = desc & " - Price Not Found."
                                                            Exit For
                                                        End If
                                                        RECSET(2).MoveNext
                                                    Loop
                                                Else
                                                    tmpPrice = 0
                                                    desc = desc & " - Price Not Found."
                                                    Exit For
                                                End If
                                            Else
                                                tmpPrice = 0
                                                desc = desc & " - Price Not Found."
                                                Exit For
                                            End If
                                        Else
                                            tmpPrice = 0
                                            desc = desc & " - Price Not Found."
                                            Exit For
                                        End If
                                    End If
                                End If
                            End If
                        Next j
                        'Free code is included in the contract
                        If RECSET(0)("supplier_type") = 1 And minRate > 0 Then
                            tmpPrice = tmpPrice - (minRate * CInt(mId(Trim$(RECSET(3)("free_code")), 5, 2)))
                        End If
                    Else
                        cExhcRate = pull_exchange(sBaseCurr, sSaleCurr, Format(DateAdd("d", RECSET(0)("start_day") + j, dDepDate), gDateFmt))
                        If RECSET(0)("supplier_type") = 1 Or RECSET(0)("supplier_type") = 8 Or RECSET(0)("supplier_type") = 10 Or RECSET(0)("supplier_type") = 12 Then
                            If RECSET(0)("supplier_type") = 8 Then
                                txtSQL$ = "SELECT cost, wkend_def, wkend_cost, days_of_week, price_quantity FROM contract_detail_view1 WHERE contract_id = " & RECSET(0)("contract_id") & " AND supplier_id = " & RECSET(0)("supplier_id") & " AND guest_config_id = " & guest & " AND room_type_id = " & RECSET(0)("room_type_id") & " AND code1 = " & cmbPax.ItemData(cmbPax.ListIndex) & " AND start_date <= CONVERT(datetime, '" & DateAdd("d", RECSET(0)("start_day") - 1, dDepDate) & "') AND end_date >= CONVERT(datetime, '" & DateAdd("d", RECSET(0)("start_day") - 1, dDepDate) & "') AND min_config <= " & RECSET(0)("no_days") & " AND max_config >= " & RECSET(0)("no_days")
                            Else
                                txtSQL$ = "SELECT cost, wkend_def, wkend_cost, days_of_week, price_quantity FROM contract_detail_view1 WHERE contract_id = " & RECSET(0)("contract_id") & " AND supplier_id = " & RECSET(0)("supplier_id") & " AND guest_config_id = " & guest & " AND room_type_id = " & RECSET(0)("room_type_id") & " AND code1 = " & RECSET(0)("code1") & " AND start_date <= CONVERT(datetime, '" & DateAdd("d", RECSET(0)("start_day") - 1, dDepDate) & "') AND end_date >= CONVERT(datetime, '" & DateAdd("d", RECSET(0)("start_day") - 1, dDepDate) & "') AND min_config <= " & RECSET(0)("no_days") & " AND max_config >= " & RECSET(0)("no_days")
                            End If
                            If InStr(1, txtRule$, "D") = 0 Then
                                txtSQL$ = txtSQL$ & " AND price_desc = " & cmbPax.ItemData(cmbPax.ListIndex)
                            End If
                        Else
                            div_pax = Val(Format(RECSET(0)("div_pax")))
                            If div_pax > 0 Then
                                txtSQL$ = "SELECT cost, wkend_def, wkend_cost, days_of_week, price_quantity FROM contract_detail_view1 WHERE contract_id = " & RECSET(0)("contract_id") & " AND supplier_id = " & RECSET(0)("supplier_id") & " AND guest_config_id = " & RECSET(1)("guest_config_id") & " AND room_type_id = " & RECSET(0)("room_type_id") & " AND code1 = " & RECSET(0)("code1") & " AND start_date <= CONVERT(datetime, '" & DateAdd("d", RECSET(0)("start_day") - 1, dDepDate) & "') AND end_date >= CONVERT(datetime, '" & DateAdd("d", RECSET(0)("start_day") - 1, dDepDate) & "') AND min_config <= " & div_pax & " AND max_config >= " & div_pax
                            Else
                                txtSQL$ = "SELECT cost, wkend_def, wkend_cost, days_of_week, price_quantity FROM contract_detail_view1 WHERE contract_id = " & RECSET(0)("contract_id") & " AND supplier_id = " & RECSET(0)("supplier_id") & " AND guest_config_id = " & RECSET(1)("guest_config_id") & " AND room_type_id = " & RECSET(0)("room_type_id") & " AND start_date <= CONVERT(datetime, '" & DateAdd("d", RECSET(0)("start_day") - 1, dDepDate) & "') AND end_date >= CONVERT(datetime, '" & DateAdd("d", RECSET(0)("start_day") - 1, dDepDate) & "')"
                            End If
                        End If
                        If ATTEMPT(3, QUERY, txtSQL, True) > 0 Then
                            If RECSET(0)("supplier_type") = 1 Or RECSET(0)("supplier_type") = 8 Or RECSET(0)("supplier_type") = 10 Or RECSET(0)("supplier_type") = 12 Then
                                Do Until RECSET(3).EOF
                                    If InStr(1, txtRule$, "D") > 0 Then
                                        tmpPrice = tmpPrice + ((RECSET(3)("cost") / cExhcRate) * RECSET(3)("price_quantity"))
                                    Else
                                        tmpPrice = tmpPrice + (RECSET(3)("cost") / cExhcRate)
                                    End If
                                    RECSET(3).MoveNext
                                Loop
                                If InStr(1, txtRule$, "D") > 0 Then
                                    tmpPrice = tmpPrice / paxCount
                                End If
                            Else
                                Do Until RECSET(3).EOF
                                    If RECSET(1)("guest_config_id") = 1 Then     'Per Item
                                        If div_pax > 0 Then
                                            tmpPrice = tmpPrice + ((RECSET(3)("price_quantity") * RECSET(3)("cost") / cExhcRate) / div_pax)
                                        Else
                                            tmpPrice = tmpPrice + ((RECSET(3)("price_quantity") * RECSET(3)("cost") / cExhcRate) / paxCount)
                                        End If
                                    Else    'Per Person
                                        tmpPrice = tmpPrice + (RECSET(3)("cost") / cExhcRate)
                                    End If
                                    RECSET(3).MoveNext
                                Loop
                            End If
                        Else
                            tmpPrice = 0
                            desc = desc & " - Price Not Found."
                        End If
                    End If
                Else
                    tmpPrice = 0
                    desc = desc & " - Price Not Found."
                End If
            'Air contracts do not have a CONTRACT_ID in package_detail_supplier
            'The contract# is stored in the comments field in package_detail_supplier
            'If left blank then it is assumed to be a Published fare
            ElseIf RECSET(0)("supplier_type") = 9 And InStr(1, Trim$(RECSET(0)("comments")), "CON:") > 0 Then
                'On Error Resume Next
                tmpstr = mId(Trim$(RECSET(0)("comments")), InStr(1, RECSET(0)("comments"), ":") + 1)
                tmpstr = Trim$(tmpstr)
                'tmpAirPrice = airCalc(MyObj, Me.Tag, dep(0)("start_date"), tmpStr, RECSET(0)("supplier_id"), RECSET(0)("flight_no"), RECSET(0)("class"), RECSET(0)("room_type_id"), RECSET(0)("code1"), RECSET(0)("est_cost"), RECSET(0)("air_detail"), cmbpax.ItemData(i), RECSET(0)("start_date"), RECSET(0)("link_id"), Left$(Trim$(RECSET(0)("comments")), 3))   'RECSET(0)("comments") = contract_id for air

                'MyObj , package_id, start_date, contract_id, supplier_id, flight_no, class, orig_id, dest_id, est_cost, air_detail, pax_type, start_day, link_id, contract_type
                
                sendString$ = "AS_TransType=FARE4^AS_Format=F^AS_ParseMode=6^AS_Gross=N^AS_Tour=Y^"
    
                txtSQL$ = "SELECT DISTINCT a.air_code AS orig_code, b.air_code AS dest_code FROM airport as a, airport as b WHERE a.airport_id = " & RECSET(0)("room_type_id") & " AND b.airport_id = " & RECSET(0)("code1")
                If ATTEMPT(3, QUERY, txtSQL, True) > 0 Then
                    orig = RECSET(3)("orig_code")
                    Dest = RECSET(3)("dest_code")
                End If
                
                'Generic airports
                txtSQL$ = "SELECT DISTINCT air_code FROM airport WHERE city_code = '" & orig & "'"
                If ATTEMPT(4, QUERY, txtSQL, True) > 0 Then
                    strAir = ""
                    airFlag = 0
                    Do Until RECSET(4).EOF
                        If airFlag = 0 Then
                            strAir = orig & "/" & orig & "," & RECSET(4)("air_code")
                            airFlag = 1
                        Else
                            strAir = strAir & "," & RECSET(4)("air_code")
                        End If
                        RECSET(4).MoveNext
                    Loop
                Else
                    strAir = orig & "/" & orig
                End If
                
                sendString$ = sendString$ & "AS_From=" & strAir & "^"
                sendString$ = sendString$ & "AS_To=" & Dest & "^"
    
                SDate = DateAdd("d", RECSET(0)("start_day") - 1, dDepDate)
    
                sendString$ = sendString$ & "AS_DepDate=" & Format(SDate, "ddmmmyy") & "^"
    
                If Trim$(RECSET(0)("air_detail")) = "R" Then 'round trip
                    sendString$ = sendString$ & "AS_FareType=" & Trim$(RECSET(0)("air_detail"))
                    If cmbPax.ItemData(cmbPax.ListIndex) = 1 Then
                        sendString$ = sendString$ & "^AS_PaxType=A^"
                    ElseIf cmbPax.ItemData(cmbPax.ListIndex) = 4 Then
                        sendString$ = sendString$ & "^AS_PaxType=C^"
                    Else
                        sendString$ = sendString$ & "^AS_PaxType=A^"
                    End If
                    sendString$ = sendString$ & "AS_Class=" & Trim$(RECSET(0)("class")) & "^AS_RetFrom=^"
                    sendString$ = sendString$ & "AS_RetTo=" & strAir & "^AS_Rules=N^"
                ElseIf Trim$(RECSET(0)("air_detail")) = "J" Then 'open jaw
                    sendString$ = sendString$ & "AS_FareType=" & Trim$(RECSET(0)("air_detail"))
                    If cmbPax.ItemData(cmbPax.ListIndex) = 1 Then
                        sendString$ = sendString$ & "^AS_PaxType=A^"
                    ElseIf cmbPax.ItemData(cmbPax.ListIndex) = 4 Then
                        sendString$ = sendString$ & "^AS_PaxType=C^"
                    Else
                        sendString$ = sendString$ & "^AS_PaxType=A^"
                    End If
                    sendString$ = sendString$ & "AS_Class=" & Trim$(RECSET(0)("class")) & "^"
                    txtSQL$ = "SELECT DISTINCT air_code, start_date FROM package_detail_supplier, airport WHERE package_detail_supplier.room_type_id = airport.airport_id AND package_id = " & Me.Tag & " AND supplier_type = 9 AND link_id = " & RECSET(0)("link_id") & " AND item_type = 'S'"
                    If ATTEMPT(3, QUERY, txtSQL, True) > 0 Then
                        sendString$ = sendString$ & "AS_RetFrom=" & RECSET(3)("air_code") & "^"
                    End If
                    sendString$ = sendString$ & "AS_RetTo=" & strAir & "^AS_Rules=N^"
                Else    'ONE WAY??
                End If
                sendString$ = sendString$ & "AS_Contract=" & tmpstr & "^"
                sendString$ = sendString$ & "AS_ExtraInfo=Y"
    
                If myObj.ConnectToServer Then
                    myObj.QUERY = sendString$
                    If myObj.RunQuery Then          'now parse response
                        sResponse$ = myObj.response
                    Else                                'Error during query
                        sResponse$ = ""
                        sError$ = "myAClient.RunQuery Failed"
                        tmpPrice = 0
                        desc = desc & " - " & sError$
                    End If
                Else                                    'Could Not Connect
                    sError$ = "myAClient.Connect Failed"
                    tmpPrice = 0
                    desc = desc & " - " & sError$
                End If
                
                If Len(sResponse$) > 0 Then
                    If Left$(Trim$(sResponse$), 3) = "Err" Then
                        sError$ = Right$(sResponse$, Len(Trim$(sResponse$)) - 4)
                        tmpPrice = 0
                        desc = Trim$(desc) & " - " & Trim$(sError$)
                    Else
                        wkendPrice = (myObj.FareWeekEnd(1) - myObj.FareMidWeek(1)) / 2  'weekend cost
                        dayOut$ = myObj.FareOutDays(1)         'Inbound weekend def
                        dayIn$ = myObj.FareRetDays(1)   'Outbound weekend def
                        tmpPrice = myObj.FareMidWeek(1)
                    End If
                Else
                    sError$ = "Unable to Connect to Air Server."
                    tmpPrice = 0
                    desc = desc & " - " & sError$
                End If
                myObj.Disconnect
                For m = 0 To 1
                    If m = 0 Then
                        wDate = Weekday(DateAdd("d", RECSET(0)("start_day") - 1, dDepDate))
                    Else
                        txtSQL$ = "SELECT DISTINCT start_date FROM package_detail_supplier, airport WHERE package_detail_supplier.room_type_id = airport.airport_id AND package_id = " & Me.Tag & " AND supplier_type = 9 AND link_id = " & RECSET(0)("link_id") & " AND item_type = 'S'"
                        If ATTEMPT(2, QUERY, txtSQL, True) > 0 Then
                            wDate = Weekday(DateAdd("d", RECSET(2)("start_date") - 1, dDepDate))
                        End If
                    End If
                    Select Case wDate
                    Case 1:
                        tmpWeek = "S"
                    Case 2:
                        tmpWeek = "M"
                    Case 3:
                        tmpWeek = "T"
                    Case 4:
                        tmpWeek = "W"
                    Case 5:
                        tmpWeek = "Q"
                    Case 6:
                        tmpWeek = "F"
                    Case 7:
                        tmpWeek = "J"
                    End Select
                    If m = 0 Then
                        If InStr(1, dayOut, tmpWeek) = 0 Then
                            tmpPrice = tmpPrice + wkendPrice  'Adds weekend cost
                        End If
                    Else
                        If InStr(1, dayIn, tmpWeek) = 0 Then
                            tmpPrice = tmpPrice + wkendPrice  'Adds weekend cost
                        End If
                    End If
                Next m
                
                'On Error GoTo 0
                
            ElseIf RECSET(0)("est_cost") > 0 Then
                If RECSET(0)("div_pax") > 0 Then
                    tmpPrice = RECSET(0)("no_days") * (RECSET(0)("est_cost") / RECSET(0)("div_pax"))
                Else
                    tmpPrice = RECSET(0)("no_days") * RECSET(0)("est_cost")
                End If
            Else
                tmpPrice = 0
            End If
            'check if item is Optional or Required Supplement or Land Supp or Air Supp
            If RECSET(0)("item_type") = "O" Or RECSET(0)("item_type") = "S" Or RECSET(0)("item_type") = "L" Or RECSET(0)("item_type") = "F" Then
                grdEdit.row = cnt
                grdEdit.col = 7
                grdEdit.CellForeColor = QBColor(8)
            End If
            grdEdit.TextArray(cnt * grdEdit.Cols + 1) = RECSET(0)("item_desc")
            grdEdit.TextArray(cnt * grdEdit.Cols + 2) = Format(DateAdd("d", RECSET(0)("start_day") - 1, dDepDate), "ddd") 'iv look for this date
            grdEdit.TextArray(cnt * grdEdit.Cols + 3) = RECSET(0)("description")
            grdEdit.TextArray(cnt * grdEdit.Cols + 4) = txtGuest$
            grdEdit.TextArray(cnt * grdEdit.Cols + 5) = txtType$
            If RECSET(0)("supplier_type") = 9 Then
                grdEdit.TextArray(cnt * grdEdit.Cols + 6) = 1
            Else
                grdEdit.TextArray(cnt * grdEdit.Cols + 6) = RECSET(0)("no_days")
            End If
            grdEdit.TextArray(cnt * grdEdit.Cols + 7) = Format(tmpPrice, "0.00")
            RECSET(0).MoveNext
        Loop
    Else
        grdEdit.Rows = grdEdit.FixedRows + 1
    End If
    Set myObj = Nothing
End Sub


Private Sub txtitem_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    KeyCode = 0
End Sub
Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = 0
End Sub


Private Function pull_exchange(base_curr As String, sale_curr As String, curr_date As Date) As Currency
Dim txtSQL$
Dim lstDate As Date
Dim currRate As Currency
'------------------------------------------------------------------------------------------
'pull_exchange pulling exchange_rate
'------------------------------------------------------------------------------------------

    txtSQL$ = "SELECT curr_start_date, exchange FROM curr WHERE currency_type = 2"
    txtSQL$ = txtSQL$ & " AND base_currency = '" & base_curr & "'"
    txtSQL$ = txtSQL$ & " AND currency_code = '" & sale_curr & "'"
    txtSQL$ = txtSQL$ & " ORDER BY curr_start_date "
    If ATTEMPT(4, QUERY, txtSQL$, True) <= 0 Then
        pull_exchange = 0
    Else
        RECSET(4).MoveFirst
        lstDate = RECSET(4)("curr_start_date")
        Do Until RECSET(4).EOF
            If RECSET(4)("curr_start_date") < curr_date Then
                lstDate = RECSET(4)("curr_start_date")
                RECSET(4).MoveNext
            Else
                Exit Do
            End If
        Loop
        If Not RECSET(4).EOF = True Then
            currRate = RECSET(4)("exchange")
        Else
            RECSET(4).MovePrevious
            currRate = RECSET(4)("exchange")
        End If
    End If
    pull_exchange = currRate
    
End Function
