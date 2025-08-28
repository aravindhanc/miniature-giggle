VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmPckgPrice 
   Caption         =   "Package Price Categories"
   ClientHeight    =   9555
   ClientLeft      =   210
   ClientTop       =   1035
   ClientWidth     =   14955
   ClipControls    =   0   'False
   ForeColor       =   &H80000008&
   Icon            =   "Frmpckgprice.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   9555
   ScaleWidth      =   14955
   Tag             =   "Company"
   Begin VB.TextBox txtItem 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      ForeColor       =   &H00000000&
      Height          =   225
      Left            =   360
      TabIndex        =   4
      Top             =   2760
      Width           =   1185
   End
   Begin VB.CheckBox chkShare 
      Alignment       =   1  'Right Justify
      Caption         =   "Share:"
      Height          =   255
      Left            =   13200
      TabIndex        =   15
      Top             =   480
      Width           =   1095
   End
   Begin VB.ComboBox cmbPromo 
      Height          =   315
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   16
      Top             =   480
      Width           =   6015
   End
   Begin VB.OptionButton optSort 
      Caption         =   "Air Cost"
      Height          =   255
      Index           =   3
      Left            =   12840
      TabIndex        =   14
      Top             =   960
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.OptionButton optSort 
      Caption         =   "Land Cost"
      Height          =   255
      Index           =   2
      Left            =   11760
      TabIndex        =   13
      Top             =   960
      Width           =   1095
   End
   Begin VB.OptionButton optSort 
      Caption         =   "Pax Type"
      Height          =   255
      Index           =   1
      Left            =   10680
      TabIndex        =   12
      Top             =   960
      Width           =   975
   End
   Begin VB.OptionButton optSort 
      Caption         =   "Start Date"
      Height          =   255
      Index           =   0
      Left            =   9480
      TabIndex        =   11
      Top             =   960
      Value           =   -1  'True
      Width           =   1095
   End
   Begin VB.PictureBox Picture1 
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   120
      ScaleHeight     =   615
      ScaleWidth      =   14655
      TabIndex        =   7
      Top             =   8880
      Width           =   14655
      Begin VB.CommandButton btnsel 
         Caption         =   "&Close"
         Height          =   375
         Index           =   4
         Left            =   13200
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   0
         Width           =   1215
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "&Save"
         Height          =   375
         Index           =   0
         Left            =   10560
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   0
         Width           =   1215
      End
   End
   Begin VB.ComboBox cmbCurr 
      Height          =   315
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   6
      Top             =   120
      Width           =   4215
   End
   Begin MSFlexGridLib.MSFlexGrid grdEdit 
      Height          =   7335
      Left            =   120
      TabIndex        =   3
      Top             =   1320
      Width           =   14775
      _ExtentX        =   26061
      _ExtentY        =   12938
      _Version        =   393216
      WordWrap        =   -1  'True
      AllowUserResizing=   3
   End
   Begin VB.ComboBox cmbPrice 
      Height          =   315
      Left            =   9480
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   120
      Width           =   4815
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Promotion:"
      Height          =   255
      Index           =   4
      Left            =   120
      TabIndex        =   17
      Top             =   480
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Sort By:"
      Height          =   255
      Index           =   3
      Left            =   8760
      TabIndex        =   10
      Top             =   960
      Width           =   615
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Sale Currency:"
      Height          =   255
      Index           =   2
      Left            =   240
      TabIndex        =   5
      Top             =   120
      Width           =   1095
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Price Plan:"
      Height          =   255
      Index           =   1
      Left            =   8520
      TabIndex        =   0
      Top             =   180
      Width           =   855
   End
   Begin VB.Label lbl 
      Caption         =   "Package Prices By Departure Date:"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   2
      Top             =   960
      Width           =   2775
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
         Caption         =   "&Print"
         Index           =   2
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Cancel"
         Index           =   4
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Edit"
      Index           =   1
      Begin VB.Menu edtmnu 
         Caption         =   "&Copy"
         Index           =   0
         Shortcut        =   ^C
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   2
      Begin VB.Menu optmnu 
         Caption         =   "&Add Price Plan ..."
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Delete Price Plan"
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Modify Price Plan ..."
         Index           =   2
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Copy Prices ..."
         Index           =   4
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   5
      End
      Begin VB.Menu optmnu 
         Caption         =   "D&elete Date(s)"
         Index           =   6
      End
      Begin VB.Menu optmnu 
         Caption         =   "D&elete Date(s) ALL Currencies"
         Index           =   7
      End
      Begin VB.Menu optmnu 
         Caption         =   "M&odify Date(s)"
         Index           =   8
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   9
      End
      Begin VB.Menu optmnu 
         Caption         =   "Modify &Sale Status"
         Index           =   10
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   11
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Round "
         Index           =   12
         Begin VB.Menu rndmnu 
            Caption         =   "Round &Up"
            Index           =   0
         End
         Begin VB.Menu rndmnu 
            Caption         =   "Round To &Nearest Number"
            Index           =   1
         End
         Begin VB.Menu rndmnu 
            Caption         =   "Round  to  Nearest &Dollar"
            Index           =   2
         End
      End
   End
End
Attribute VB_Name = "frmPckgPrice"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading     As Boolean
Dim bFlag       As Boolean
Dim reload      As Boolean
Dim currentColumn As Integer
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long


Private Sub loadPrices()
Dim i As Integer
Dim j As Integer
Dim txtSQL$
Dim rcds&
Dim LastDate As String
Dim saveDate As Date

    grdEdit.clear
    
    grdEdit.TextArray(1) = "Departure Date(s)"
    grdEdit.TextArray(2) = "Pax Type"
    grdEdit.TextArray(3) = "Pax Qty"
    grdEdit.TextArray(4) = "Land Cost"
    grdEdit.TextArray(5) = "Air Cost"   'Hidden
    grdEdit.TextArray(6) = "Land Markup"
    grdEdit.TextArray(7) = "Air Markup"   'Hidden
    grdEdit.TextArray(8) = "Land Price"
    grdEdit.TextArray(9) = "Air Price"   'Hidden
    grdEdit.TextArray(10) = "Total Price"
    grdEdit.TextArray(11) = "Min Comm (Land)"
    grdEdit.TextArray(12) = "Max Comm (Land)"
    grdEdit.TextArray(13) = "Non Comm (Land)"
    grdEdit.TextArray(14) = "GST (Land)"
    grdEdit.TextArray(15) = "Min Comm (Air)"   'Hidden
    grdEdit.TextArray(16) = "Max Comm (Air)"   'Hidden
    grdEdit.TextArray(17) = "Non Comm (Air)"   'Hidden
    grdEdit.TextArray(18) = "GST (Air)"   'Hidden
    grdEdit.TextArray(19) = "Sell on Web"
    grdEdit.TextArray(20) = "Sell on Trade"
    grdEdit.TextArray(21) = "Restricted"
    grdEdit.TextArray(22) = "Sale Status"
    
    If cmbPrice.ListIndex < 0 Then Exit Sub
    If cmbCurr.ListIndex < 0 Then Exit Sub
    If cmbPromo.ListIndex < 0 Then Exit Sub
    
    Loading = True
    
    j = 0
                                    
    'read database
    txtSQL$ = "SELECT start_date, end_date, lookup.description AS pax, pax_quantity, cost, air_cost, markup, markup_air, air_price, price, min_comm, max_comm, air_min, air_max, pax_type, non_commission, gst, air_gst, air_non, A.description as sale_stat, A.id as sale_stat_id " & _
            ", price_consumer_web, price_travel_trade, restricted_price " & _
            "FROM dbo.package_price (nolock), dbo.lookup (nolock), dbo.lookup (nolock) as A " & _
            "WHERE package_id = " & Me.Tag & " AND lookup.id = pax_type AND lookup.type = 'FIT PRICE CATEGORY' AND A.type = 'PACKAGE SALE STATUS' AND A.id = package_price.sale_status AND price_config_id = " & cmbPrice.ItemData(cmbPrice.ListIndex) & " AND sale_curr = '" & Left(Trim(cmbCurr.Text), 3) & "' AND sale_code = '" & cmbPromo.Text & "'"
    If optSort(0).Value = True Then
        txtSQL$ = txtSQL$ & " ORDER BY start_date"
    ElseIf optSort(1).Value = True Then
        txtSQL$ = txtSQL$ & " ORDER BY pax_type, start_date"
    ElseIf optSort(2).Value = True Then
        txtSQL$ = txtSQL$ & " ORDER BY cost, start_date"
    Else
        txtSQL$ = txtSQL$ & " ORDER BY air_cost, start_date"
    End If
    
    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
    
    If rcds& > 0 Then
        grdEdit.Rows = grdEdit.FixedRows + rcds&
        If RECSET(0)("start_date") <> RECSET(0)("end_date") Then
            grdEdit.ColWidth(1) = 2100
        Else
            grdEdit.ColWidth(1) = 1200
        End If
        For i = 0 To grdEdit.Cols - 1
            grdEdit.row = 0
            grdEdit.col = i
            grdEdit.CellAlignment = flexAlignLeftCenter
            grdEdit.CellForeColor = QBColor(4)
        Next i
        For i = 1 To grdEdit.Rows - 1
            grdEdit.col = 0
            grdEdit.row = i
            grdEdit.CellAlignment = flexAlignRightCenter
            grdEdit.CellForeColor = QBColor(1)
        Next i
        LastDate = ""
        Do Until RECSET(0).EOF
            j = j + 1
            grdEdit.RowData(j) = RECSET(0)("pax_type")
            'load cell data
            If lbl(1).Tag = 1 Then
                grdEdit.TextArray(j * grdEdit.Cols) = Format(RECSET(0)("start_date"), gDateFmt)
                If LastDate <> Format(RECSET(0)("start_date"), gDateFmt) Then
                    grdEdit.TextArray(j * grdEdit.Cols + 1) = Format(RECSET(0)("start_date"), gDateFmt)
                Else
                    grdEdit.TextArray(j * grdEdit.Cols + 1) = ""
                End If
            Else
                grdEdit.TextArray(j * grdEdit.Cols) = Format(RECSET(0)("start_date"), gDateFmt) & " - " & Format(RECSET(0)("end_date"), gDateFmt)
                If LastDate <> Format(RECSET(0)("start_date"), gDateFmt) Then
                    grdEdit.TextArray(j * grdEdit.Cols + 1) = Format(RECSET(0)("start_date"), gDateFmt) & " - " & Format(RECSET(0)("end_date"), gDateFmt)
                Else
                    grdEdit.TextArray(j * grdEdit.Cols) = ""
                End If
            End If
            
            grdEdit.TextArray(j * grdEdit.Cols + 2) = RECSET(0)("pax")
            grdEdit.TextArray(j * grdEdit.Cols + 3) = RECSET(0)("pax_quantity")
            
            If RECSET(0)("price_consumer_web") = 0 Then
                grdEdit.TextArray(j * grdEdit.Cols + 19) = "N"
            Else
                grdEdit.TextArray(j * grdEdit.Cols + 19) = "Y"
            End If
            If RECSET(0)("price_travel_trade") = 0 Then
                grdEdit.TextArray(j * grdEdit.Cols + 20) = "N"
            Else
                grdEdit.TextArray(j * grdEdit.Cols + 20) = "Y"
            End If
            If RECSET(0)("restricted_price") = 0 Then
                grdEdit.TextArray(j * grdEdit.Cols + 21) = "N"
            Else
                grdEdit.TextArray(j * grdEdit.Cols + 21) = "Y"
            End If
            
            grdEdit.TextArray(j * grdEdit.Cols + 4) = Format(RECSET(0)("cost"), "0.00")
            grdEdit.TextArray(j * grdEdit.Cols + 5) = Format(RECSET(0)("air_cost"), "0.00")
            grdEdit.TextArray(j * grdEdit.Cols + 6) = Val(RECSET(0)("markup")) * 100
            grdEdit.TextArray(j * grdEdit.Cols + 7) = Val(RECSET(0)("markup_air")) * 100
            grdEdit.TextArray(j * grdEdit.Cols + 8) = Format(RECSET(0)("price"), "0.00")
            grdEdit.TextArray(j * grdEdit.Cols + 9) = Format(RECSET(0)("air_price"), "0.00")
            grdEdit.TextArray(j * grdEdit.Cols + 10) = Format(RECSET(0)("air_price") + RECSET(0)("price"), "0.00")
            grdEdit.TextArray(j * grdEdit.Cols + 11) = Format(RECSET(0)("min_comm") * 100)
            grdEdit.TextArray(j * grdEdit.Cols + 12) = Format(RECSET(0)("max_comm") * 100)
            grdEdit.TextArray(j * grdEdit.Cols + 13) = Format(RECSET(0)("non_commission"), "0.00")
            grdEdit.TextArray(j * grdEdit.Cols + 14) = Format(RECSET(0)("gst"), "0.00")
            grdEdit.TextArray(j * grdEdit.Cols + 15) = Format(RECSET(0)("air_min") * 100)
            grdEdit.TextArray(j * grdEdit.Cols + 16) = Format(RECSET(0)("air_max") * 100)
            grdEdit.TextArray(j * grdEdit.Cols + 17) = Format(RECSET(0)("air_non"), "0.00")
            grdEdit.TextArray(j * grdEdit.Cols + 18) = Format(RECSET(0)("air_gst"), "0.00")
            grdEdit.TextArray(j * grdEdit.Cols + 22) = RECSET(0)("sale_stat")
            grdEdit.TextArray(j * grdEdit.Cols + 23) = RECSET(0)("sale_stat_id")
            LastDate = Format(RECSET(0)("start_date"), gDateFmt)
            RECSET(0).MoveNext
        Loop
    End If
    
    Loading = False     'form is loaded and now ready to display
    
    'Load Share Type
    If cmbCurr.ListIndex >= 0 And cmbPrice.ListIndex >= 0 Then
        txtSQL$ = "SELECT DISTINCT share_type FROM package_price WHERE package_id = " & Me.Tag & " AND guest_config_id > 0 AND sale_curr = '" & Left(Trim(cmbCurr.Text), 3) & "' AND price_config_id = " & cmbPrice.ItemData(cmbPrice.ListIndex)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            chkShare.Value = RECSET(0)("share_type")
        End If
    End If
    
    Call grdEdit_Click

End Sub

Private Sub btnsel_Click(Index As Integer)
    flemnu_Click (Index)
End Sub

Private Sub cmbCurr_Click()
Dim txtSQL$

    Call loadPricePlan
    If reload = True Then
        Call loadPrices
    End If
End Sub

Private Sub cmbPrice_Click()
Dim txtSQL$
    
    If reload = True Then
        Call loadPrices
    End If
End Sub

Private Sub cmbPromo_Click()
    
    If reload = True Then
        Call loadPrices
    End If
End Sub
Private Sub edtmnu_Click(Index As Integer)
    Select Case Index
    Case 0:     'copy
        'grdEdit.Col = 1
        'grdEdit.ColSel = grdEdit.Cols - 1
        Clipboard.SetText grdEdit.clip
    End Select
End Sub
Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$, frmTxt$
Dim i As Integer
Dim consumer_web As String
Dim travel_trade As String
Dim restricted_price As String
Dim cost As Currency
Dim price As Currency
Dim air_cost As Currency
Dim air_price As Currency
Dim non_comm As Currency
Dim gst As Currency
Dim air_non As Currency
Dim air_gst As Currency
Dim mrkup As Single
Dim mrkup_air As Single
Dim min_comm As Single
Dim max_comm As Single
Dim air_min As Single
Dim air_max As Single
Dim wkend_cost As Single
Dim share_type As Integer
Dim sale_status As Variant
Dim wkend_def As String
Dim depdate As Date
Dim frmGrpTxt$
Dim rptName As String, rptTitle As String
Dim sort() As String, param() As String
Dim subfrmTxt() As String

    Select Case Index
    Case 0:     'Save
        If lbl(0).Tag = 1 Then
            Call MsgBox("Package is On Sale.  Package can not be modified.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        gDB.BeginTrans
        
        For i = 1 To grdEdit.Rows - 1
            If InStr(grdEdit.TextArray(i * grdEdit.Cols), "-") = 0 Then
                If grdEdit.TextArray(i * grdEdit.Cols) <> "" Then
                    depdate = grdEdit.TextArray(i * grdEdit.Cols)
                End If
            Else
                depdate = Trim(Left(grdEdit.TextArray(i * grdEdit.Cols), InStr(grdEdit.TextArray(i * grdEdit.Cols), "-") - 1))
            End If
            cost = Val(grdEdit.TextArray(i * grdEdit.Cols + 4))
            air_cost = Val(grdEdit.TextArray(i * grdEdit.Cols + 5))
            mrkup = Val(grdEdit.TextArray(i * grdEdit.Cols + 6)) / 100
            mrkup_air = Val(grdEdit.TextArray(i * grdEdit.Cols + 7)) / 100
            price = Val(grdEdit.TextArray(i * grdEdit.Cols + 8))
            air_price = Val(grdEdit.TextArray(i * grdEdit.Cols + 9))
            min_comm = Val(grdEdit.TextArray(i * grdEdit.Cols + 11)) / 100
            max_comm = Val(grdEdit.TextArray(i * grdEdit.Cols + 12)) / 100
            non_comm = Val(grdEdit.TextArray(i * grdEdit.Cols + 13))
            gst = Val(grdEdit.TextArray(i * grdEdit.Cols + 14))
            air_min = Val(grdEdit.TextArray(i * grdEdit.Cols + 15)) / 100
            air_max = Val(grdEdit.TextArray(i * grdEdit.Cols + 16)) / 100
            air_non = Val(grdEdit.TextArray(i * grdEdit.Cols + 17))
            air_gst = Val(grdEdit.TextArray(i * grdEdit.Cols + 18))
            If (grdEdit.TextArray(i * grdEdit.Cols + 19)) = "Y" Then
                consumer_web = 1
            Else
                consumer_web = 0
            End If
            If (grdEdit.TextArray(i * grdEdit.Cols + 20)) = "Y" Then
                travel_trade = 1
            Else
                travel_trade = 0
            End If
            If (grdEdit.TextArray(i * grdEdit.Cols + 21)) = "Y" Then
                restricted_price = 1
            Else
                restricted_price = 0
            End If
            sale_status = Val(grdEdit.TextMatrix(i, 23))
            share_type = chkShare.Value
                       
            txtSQL$ = "UPDATE package_price SET share_type = " & share_type & ", price_consumer_web = " & consumer_web & ", price_travel_trade = " & travel_trade & ", restricted_price = " & restricted_price & ", cost = " & cost & ", air_cost = " & air_cost & ", price = " & price & ", air_price = " & air_price & ", markup = " & mrkup & ", markup_air = " & mrkup_air & ", min_comm = " & min_comm & ", max_comm = " & max_comm & ", air_min = " & air_min & ", air_max = " & air_max & ", non_commission = " & non_comm & ", gst = " & gst & ", air_non = " & air_non & ", air_gst = " & air_gst & ", sale_status = " & sale_status & " WHERE package_id = " & Me.Tag & " AND start_date = CONVERT(datetime, '" & depdate & "') AND price_config_id = " & cmbPrice.ItemData(cmbPrice.ListIndex) & " AND pax_type = " & grdEdit.RowData(i) & " AND sale_curr = '" & Left(Trim(cmbCurr.Text), 3) & "' AND sale_code = '" & cmbPromo.Text & "'"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
        Next i
        
        gCHANGE = True
        gDB.CommitTrans
        Call MsgBox("You Data has been Successfully Saved.", vbExclamation, GetAppTitle)
        
        flemnu(0).enabled = False
        btnsel(0).enabled = False
        cmbPrice.enabled = True
        
        Exit Sub
    
    Case 2:     'Print
        frmTxt$ = "{package_price.package_id} = " & Me.Tag
        frmGrpTxt = ""
        ReDim param(0)
        ReDim sort(0)
        ReDim subfrmTxt(0)
        rptName = gRPTDIR & "pckg_price.rpt"
        rptTitle = "Package Price Report"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    
    Case 4:     'Close
        Unload Me
        
    End Select
    
End Sub

Private Sub Form_Activate()
Dim txtSQL$
Dim i As Integer
    
    reload = False
    If Loading Then

        'Load Currencies
        cmbCurr.clear
        txtSQL$ = "SELECT DISTINCT 0, currency_code + ' - ' + description, currency_code, package_price.sale_curr FROM dbo.curr (nolock), dbo.package_price (nolock) " & _
                "WHERE base_currency = '" & gCurr & "' AND currency_type = 2 AND package_price.sale_curr = currency_code AND package_price.package_id = " & Me.Tag & " ORDER BY currency_code"
        Call LoadBox(cmbCurr, txtSQL$, 0)

        Call loadPricePlan
        
        txtSQL$ = "SELECT DISTINCT status1 FROM dbo.package_header (nolock) WHERE package_id = " & Me.Tag
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            If RECSET(0)("status1") = "S" Or RECSET(0)("status1") = "I" Then
                optmnu(0).enabled = False
                optmnu(1).enabled = False
                optmnu(2).enabled = False
                optmnu(4).enabled = False
                optmnu(6).enabled = False
                optmnu(7).enabled = False
                optmnu(12).enabled = False
                mnu(2).enabled = False
                lbl(0).Tag = 1
            Else
                mnu(2).enabled = True
                lbl(0).Tag = 0
            End If
        End If
    End If
    
    Loading = False
    reload = True
    
End Sub

Private Sub Form_Load()

    Loading = True
    bFlag = False
    gCHANGE = False
    
    grdEdit.Cols = 24
    grdEdit.RowHeight(0) = 600
    grdEdit.ColWidth(0) = 0
    grdEdit.ColWidth(1) = 2100  'Dept Date
    grdEdit.ColWidth(2) = 800   'Pax Type
    grdEdit.ColWidth(3) = 500   'Pax Qty
    grdEdit.ColWidth(4) = 900   'Land Cost
    grdEdit.ColWidth(5) = 0     'Air Cost....hidden
    grdEdit.ColWidth(6) = 700   'Land Markup
    grdEdit.ColWidth(7) = 0     'Air Markup....hidden
    grdEdit.ColWidth(8) = 800   'Land Price
    grdEdit.ColWidth(9) = 0   'Air Price....hidden
    grdEdit.ColWidth(10) = 900  'Total price
    grdEdit.ColWidth(11) = 600  'Min Comm (land)
    grdEdit.ColWidth(12) = 600  'Max Comm (land)
    grdEdit.ColWidth(13) = 600  'Non Comm (land)
    grdEdit.ColWidth(14) = 600  'GST (Land)
    grdEdit.ColWidth(15) = 0  'Min Comm (air)....hidden
    grdEdit.ColWidth(16) = 0  'Max Comm (air)....hidden
    grdEdit.ColWidth(17) = 0  'Non Comm (air)....hidden
    grdEdit.ColWidth(18) = 0  'GST (air)....hidden
    If gOffID = 1 Then
        grdEdit.ColWidth(19) = 600  'Web
        grdEdit.ColWidth(20) = 600  'Trade
        grdEdit.ColWidth(21) = 900  'Restricted
    Else
        grdEdit.ColWidth(19) = 0    'Web
        grdEdit.ColWidth(20) = 0    'Trade
        grdEdit.ColWidth(21) = 0    'Resticted
    End If
    grdEdit.ColWidth(22) = 1500     'Sale Status
    grdEdit.ColWidth(23) = 0
    grdEdit.FixedCols = 2
    
    flemnu(0).enabled = False
    btnsel(0).enabled = False
    cmbPrice.enabled = True
    txtItem.ZOrder 1
    
    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub grdEdit_Click()
    grdEdit_EnterCell
End Sub
Private Sub grdEdit_DblClick()
    If grdEdit.col = 22 Then 'change sale status
        Call optmnu_Click(9)
    End If
End Sub
Private Sub grdEdit_EnterCell()

    currentColumn = grdEdit.col

    If Loading Then Exit Sub
        
    If Val(lbl(0).Tag) = 1 And grdEdit.col < grdEdit.Cols - 1 Then Exit Sub
    If grdEdit.row > 0 Then
        If grdEdit.col = 4 Or grdEdit.col = 6 Or grdEdit.col = 8 Or grdEdit.col = 11 Or grdEdit.col = 12 Or grdEdit.col = 13 Or grdEdit.col = 14 Or grdEdit.col = 19 Or grdEdit.col = 20 Or grdEdit.col = 21 Then
            txtItem.Move grdEdit.Left + grdEdit.CellLeft, grdEdit.Top + grdEdit.CellTop, grdEdit.cellwidth, grdEdit.cellheight
            txtItem.Text = grdEdit.Text
            txtItem.SetFocus
            txtItem.ZOrder 0
        Else
            txtItem.ZOrder 1
        End If
    Else
        txtItem.ZOrder 1
    End If
    
End Sub
Private Sub grdEdit_LeaveCell()
Dim i As Integer

    If Loading Then Exit Sub
    If Val(lbl(0).Tag) = 1 And grdEdit.col < grdEdit.Cols - 1 Then Exit Sub
    'If bFlag = True And (grdEdit.col = 8 Or grdEdit.col = 9) Then
    '    bFlag = False
    '    Exit Sub
    'End If
    If grdEdit.row > 0 Then
        If grdEdit.col = 4 Or grdEdit.col = 6 Or grdEdit.col = 8 Or grdEdit.col = 11 Or grdEdit.col = 12 Or grdEdit.col = 13 Or grdEdit.col = 14 Or grdEdit.col = 19 Or grdEdit.col = 20 Or grdEdit.col = 21 Then
            If grdEdit.Text <> txtItem.Text Then
                If grdEdit.col = 19 Or grdEdit.col = 20 Or grdEdit.col = 21 Then
                    If UCase(txtItem.Text) = "Y" Then
                        grdEdit.Text = "Y"
                    ElseIf UCase(txtItem.Text) = "N" Then
                        grdEdit.Text = "N"
                    Else
                        grdEdit.Text = grdEdit.Text
                    End If
                Else
                    If grdEdit.col = 4 Or grdEdit.col = 8 Or grdEdit.col = 14 Then
                        grdEdit.Text = Format(txtItem.Text, "0.00")
                    Else
                        grdEdit.Text = txtItem.Text
                    End If
                End If
                
                grdEdit.CellAlignment = flexAlignRightCenter
                
                gCHANGE = True
                
                Loading = True
                Select Case grdEdit.col
                Case 4:
                    grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col + 7) = Format(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col) * (1 + (grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col + 2) / 100)), "0.00")
                    grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col + 9) = Format(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col) * (1 + (grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col + 2) / 100)), "0.00")
                'Case 5:
                '    grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col + 4) = Format(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col) * (1 + (grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col + 2) / 100)), "0.00")
                '    grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col + 5) = Format(Val(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col + 3)) + Val(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col + 4)), "0.00")
                Case 6:
                    grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col + 2) = Format(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col - 2) * (1 + (grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col) / 100)), "0.00")
                    grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col + 7) = Format(Val(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col + 2)) + Val(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col + 3)), "0.00")
                'Case 7:
                '    grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col + 2) = Format(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col - 2) * (1 + (grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col) / 100)), "0.00")
                '    grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col + 3) = Format(Val(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col + 1)) + Val(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col + 2)), "0.00")
                Case 8:
                    grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col + 2) = Format(Val(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col)) + Val(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col + 1)), "0.00")
                'Case 9:
                '    grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col + 1) = Format(Val(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col)) + Val(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col - 1)), "0.00")
                End Select
                
                Loading = False
                
            End If
            flemnu(0).enabled = True
            btnsel(0).enabled = True
            cmbPrice.enabled = False
            txtItem.ZOrder 1
        End If
    End If
    
End Sub
Private Sub grdEdit_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = vbRightButton And mnu(2).enabled = True Then
        PopupMenu mnu(2)
    End If
End Sub
Private Sub grdEdit_Scroll()
    txtItem.ZOrder 1
End Sub

Private Sub optmnu_Click(Index As Integer)
Dim txtSQL$
Dim plan$
Dim i As Integer
Dim j As Integer
Dim stDate As String
Dim endDate As String
Dim sstat As String
Dim sPrice As String
Dim cPrice As Currency
Dim x       As String
Dim strStartDate As String
Dim strEndDate As String

    Select Case Index
    Case 0:     'Add Price Plan
        gMODIFY = False
        gCHANGEITEM = False
        LoadVBForm frmAddPckgPrice
        frmAddPckgPrice.Tag = Me.Tag
        frmAddPckgPrice.txtItem(3).Tag = lbl(1).Tag
        frmAddPckgPrice.Caption = frmAddPckgPrice.Caption & " [Package #" & Me.Tag & "]"
        frmAddPckgPrice.Show vbModal
        If gCHANGEITEM Then
            gCHANGE = True
            'Load Currencies
            cmbCurr.clear
            txtSQL$ = "SELECT DISTINCT 0, currency_code + ' - ' + description, currency_code, package_price.sale_curr FROM dbo.curr (nolock), dbo.package_price (nolock) WHERE base_currency = '" & gCurr & "' AND currency_type = 2 AND package_price.sale_curr = currency_code AND package_price.package_id = " & Me.Tag & " ORDER BY currency_code"
            Call LoadBox(cmbCurr, txtSQL$, 0)
    
            Call loadPricePlan
            
            Call ChooseText(cmbPrice, Trim(frmAddPckgPrice.cmbPricePlan.Text))
            Call ChooseText_wDash(cmbCurr, Trim$(Left$(Trim$(frmAddPckgPrice.cmbCurr.Text), InStr(frmAddPckgPrice.cmbCurr.Text, "-") - 1)))
            Call ChooseText(cmbPromo, Trim(frmAddPckgPrice.cmbSale.Text))
        End If
        Unload frmAddPckgPrice
        Set frmAddPckgPrice = Nothing

    Case 1:     'Delete Price Plan
        If cmbPrice.ListIndex > -1 Then
            If Not IsNumeric(grdEdit.ColData(grdEdit.col)) Then Exit Sub
            If Trim(grdEdit.TextMatrix(1, 1)) = "" Then Exit Sub
            
            If MsgBox("Are you sure you want to DELETE this Pricing Plan [" & cmbPrice.Text & "] for this Currency [" & Left(Trim(cmbCurr.Text), 3) & "] ?", vbYesNo, GetAppTitle) = vbNo Then
                Exit Sub
            End If
            
            txtSQL$ = "DELETE FROM dbo.package_price WHERE package_id = " & Me.Tag & " AND price_config_id = " & cmbPrice.ItemData(cmbPrice.ListIndex) & " AND sale_curr = '" & Left(Trim(cmbCurr.Text), 3) & "' AND sale_code = '" & cmbPromo.Text & "'"
            If chkShare.Value = vbChecked Then
                txtSQL$ = txtSQL$ & " AND share_type = 1"
            Else
                txtSQL$ = txtSQL$ & " AND share_type = 0"
            End If
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                Exit Sub
            End If
            'Load Currencies
            cmbCurr.clear
            cmbPrice.clear
            cmbPromo.clear
            grdEdit.clear
            
            txtSQL$ = "SELECT DISTINCT 0, currency_code + ' - ' + description, currency_code, package_price.sale_curr FROM dbo.curr (nolock), dbo.package_price (nolock) WHERE base_currency = '" & gCurr & "' AND currency_type = 2 AND package_price.sale_curr = currency_code AND package_price.package_id = " & Me.Tag & " ORDER BY currency_code"
            Call LoadBox(cmbCurr, txtSQL$, 0)
    
            Call loadPricePlan
        End If
        
    Case 2:     'Modify Price Plan
        If cmbPrice.ListIndex < 0 Then Exit Sub
        If Trim(grdEdit.TextMatrix(1, 1)) = "" Then Exit Sub

        LoadVBForm frmAddPckgPrice
        gMODIFY = True
        gCHANGEITEM = False
        frmAddPckgPrice.Tag = Me.Tag
        frmAddPckgPrice.cmbSale.enabled = False
        frmAddPckgPrice.cmdAddPromo.enabled = False
        frmAddPckgPrice.cmdNewPricePlan.enabled = False
        frmAddPckgPrice.cmbPricePlan.enabled = False
        frmAddPckgPrice.cmbSale.Tag = cmbPromo.Text
        'Call ChooseText(frmAddPckgPrice.cmbSale, cmbPromo.Text)
        'commented out while questioning need.
        'frmAddPckgPrice.txtItem(1).Text = cmbPrice.ItemData(cmbPrice.ListIndex)
        frmAddPckgPrice.cmbPricePlan.Tag = cmbPrice.ItemData(cmbPrice.ListIndex)
        frmAddPckgPrice.txtItem(3).Tag = lbl(1).Tag
        frmAddPckgPrice.Caption = frmAddPckgPrice.Caption & " [Package #" & Me.Tag & "]"
        frmAddPckgPrice.cmbCurr.Tag = frmPckgPrice.cmbCurr.Text
        frmAddPckgPrice.Show vbModal
        If gCHANGEITEM = True Then
            cmbPrice.List(cmbPrice.ListIndex) = frmAddPckgPrice.cmbSale.Text
            Call loadPricePlan
            gCHANGE = True
             Call ChooseText(cmbPrice, Trim(frmAddPckgPrice.cmbPricePlan.Text))
             Call ChooseText_wDash(cmbCurr, Trim$(Left$(Trim$(frmAddPckgPrice.cmbCurr.Text), InStr(frmAddPckgPrice.cmbCurr.Text, "-") - 1)))
             Call ChooseText(cmbPromo, Trim(frmAddPckgPrice.cmbSale.Text))
         End If
        Unload frmAddPckgPrice
        Set frmAddPckgPrice = Nothing
    
    Case 4:     'Copy Prices
        LoadVBForm frmPckgPrice2
        frmPckgPrice2.Tag = Me.Tag
        frmPckgPrice2.Show vbModal
        Call loadPrices
        
    Case 6:     'Delete Date(s)
        If grdEdit.row < 1 Then Exit Sub
        If grdEdit.Text = "" Then Exit Sub
        If Trim(grdEdit.TextMatrix(1, 1)) = "" Then Exit Sub
        
        If grdEdit.TextArray(grdEdit.row * grdEdit.Cols + 1) = "" Then
            Call MsgBox("Only adult rows may be deleted.  Please choose a row containing an Adult Pax Type.", vbExclamation, GetAppTitle)
            Exit Sub
        Else
            If lbl(1).Tag = 1 Then
                For i = grdEdit.row To grdEdit.rowsel Step 1
                    If grdEdit.TextArray(i * grdEdit.Cols + 1) <> "" Then
                        If i = grdEdit.row Then
                            strStartDate = grdEdit.TextArray(i * grdEdit.Cols + 1)
                            strEndDate = grdEdit.TextArray(i * grdEdit.Cols + 1)
                        Else
                            strEndDate = grdEdit.TextArray(i * grdEdit.Cols + 1)
                        End If
                    Else
                        Call MsgBox("Please Only select the first row.", vbExclamation, GetAppTitle)
                        Exit Sub
                    End If
                Next i
                If MsgBox("Are you sure you want to DELETE " & strStartDate & " - " & strEndDate & " from this price plan [" & cmbPrice.Text & "] for this Currency [" & Left(Trim(cmbCurr.Text), 3) & "] ?", vbYesNoCancel, "Deleting Date(s)") = vbYes Then
                    txtSQL$ = "DELETE FROM dbo.package_price WHERE package_id = " & Me.Tag & " AND price_config_id = " & Val(cmbPrice.ItemData(cmbPrice.ListIndex)) & " AND sale_curr = '" & Left(Trim(cmbCurr.Text), 3) & "' AND sale_code = '" & cmbPromo.Text & "' AND start_date BETWEEN CONVERT(datetime, '" & strStartDate & "') AND CONVERT(datetime, '" & strEndDate & "')"
                    If chkShare.Value = vbChecked Then
                        txtSQL$ = txtSQL$ & " AND share_type = 1"
                    Else
                        txtSQL$ = txtSQL$ & " AND share_type = 0"
                    End If
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                        Call MsgBox("Error removing Prices.", vbExclamation, GetAppTitle)
                        Exit Sub
                    End If
                    
                    For i = grdEdit.rowsel To grdEdit.row Step -1
                        If grdEdit.Rows = 2 Then
                            Call grdEdit.clear
                        Else
                            grdEdit.RemoveItem (grdEdit.row)    'removes the item from grdCnt
                        End If
                        Call loadPrices
                    Next i
                End If
            Else
                For i = grdEdit.row To grdEdit.rowsel Step 1
                    If grdEdit.TextArray(i * grdEdit.Cols + 1) = "" Then
                        Call MsgBox("Please Only select the first row.", vbExclamation, GetAppTitle)
                        Exit Sub
                    End If
                Next i
                If grdEdit.rowsel = grdEdit.row Then
                    strStartDate = grdEdit.TextArray(grdEdit.row * grdEdit.Cols + 1)
                Else
                    strStartDate = "(" & grdEdit.TextArray(grdEdit.row * grdEdit.Cols + 1) & ") - (" & grdEdit.TextArray(grdEdit.rowsel * grdEdit.Cols + 1) & ")"
                End If
                If MsgBox("Are you sure you want to DELETE " & strStartDate & " from this price plan [" & cmbPrice.Text & "] for this Currency [" & Left(Trim(cmbCurr.Text), 3) & "] ?", vbYesNoCancel, "Deleting Date(s)") = vbYes Then
                    For i = grdEdit.rowsel To grdEdit.row Step -1
                        txtSQL$ = "DELETE FROM dbo.package_price WHERE package_id = " & Me.Tag & " AND price_config_id = " & Val(cmbPrice.ItemData(cmbPrice.ListIndex)) & " AND sale_curr = '" & Left(Trim(cmbCurr.Text), 3) & "' AND sale_code = '" & cmbPromo.Text & "' AND start_date = CONVERT(datetime, '" & Trim(Left(grdEdit.TextArray(i * grdEdit.Cols + 1), InStr(grdEdit.TextArray(i * grdEdit.Cols + 1), "-") - 1)) & "') AND end_date = CONVERT(datetime, '" & Trim(Right(grdEdit.TextArray(i * grdEdit.Cols + 1), Len(grdEdit.TextArray(i * grdEdit.Cols + 1)) - InStr(grdEdit.TextArray(i * grdEdit.Cols + 1), "-") - 1)) & "')"
                        If chkShare.Value = vbChecked Then
                            txtSQL$ = txtSQL$ & " AND share_type = 1"
                        Else
                            txtSQL$ = txtSQL$ & " AND share_type = 0"
                        End If
                        If ATTEMPT(0, TRANSACTION, txtSQL$, False) >= 0 Then
                            If grdEdit.Rows = 2 Then
                                Call grdEdit.clear
                            Else
                                grdEdit.RemoveItem (grdEdit.row)    'removes the item from grdCnt
                            End If
                            Call loadPrices
                        End If
                    Next i
                End If
            End If
        End If
    
    Case 7:     'Delete Date(s) ALL Currencies
        If grdEdit.row < 1 Then Exit Sub
        If grdEdit.Text = "" Then Exit Sub
        If Trim(grdEdit.TextMatrix(1, 1)) = "" Then Exit Sub
        
        If grdEdit.TextArray(grdEdit.row * grdEdit.Cols + 1) = "" Then
            Call MsgBox("Only adult rows may be deleted.  Please choose a row containing an Adult Pax Type.", vbExclamation, GetAppTitle)
            Exit Sub
        Else
            If lbl(1).Tag = 1 Then
                For i = grdEdit.row To grdEdit.rowsel Step 1
                    If grdEdit.TextArray(i * grdEdit.Cols + 1) <> "" Then
                        If i = grdEdit.row Then
                            strStartDate = grdEdit.TextArray(i * grdEdit.Cols + 1)
                            strEndDate = grdEdit.TextArray(i * grdEdit.Cols + 1)
                        Else
                            strEndDate = grdEdit.TextArray(i * grdEdit.Cols + 1)
                        End If
                    Else
                        Call MsgBox("Please Only select the first row.", vbExclamation, GetAppTitle)
                        Exit Sub
                    End If
                Next i
                If MsgBox("Are you sure you want to DELETE " & strStartDate & " - " & strEndDate & " from this price plan [" & cmbPrice.Text & "] for ALL Currencies ?", vbYesNoCancel, "Deleting Date(s)") = vbYes Then
                    txtSQL$ = "DELETE FROM dbo.package_price WHERE package_id = " & Me.Tag & " AND price_config_id = " & Val(cmbPrice.ItemData(cmbPrice.ListIndex)) & " AND sale_code = '" & cmbPromo.Text & "' AND start_date BETWEEN CONVERT(datetime, '" & strStartDate & "') AND CONVERT(datetime, '" & strEndDate & "')"
                    If chkShare.Value = vbChecked Then
                        txtSQL$ = txtSQL$ & " AND share_type = 1"
                    Else
                        txtSQL$ = txtSQL$ & " AND share_type = 0"
                    End If
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                        Call MsgBox("Error removing Prices.", vbExclamation, GetAppTitle)
                        Exit Sub
                    End If
                    For i = grdEdit.rowsel To grdEdit.row Step -1
                        If grdEdit.Rows = 2 Then
                            Call grdEdit.clear
                        Else
                            grdEdit.RemoveItem (grdEdit.row)    'removes the item from grdCnt
                        End If
                        Call loadPrices
                    Next i
                End If
            Else
                For i = grdEdit.row To grdEdit.rowsel Step 1
                    If grdEdit.TextArray(i * grdEdit.Cols + 1) = "" Then
                        Call MsgBox("Please Only select the first row.", vbExclamation, GetAppTitle)
                        Exit Sub
                    End If
                Next i
                If grdEdit.rowsel = grdEdit.row Then
                    strStartDate = grdEdit.TextArray(grdEdit.row * grdEdit.Cols + 1)
                Else
                    strStartDate = "(" & grdEdit.TextArray(grdEdit.row * grdEdit.Cols + 1) & ") - (" & grdEdit.TextArray(grdEdit.rowsel * grdEdit.Cols + 1) & ")"
                End If
                If MsgBox("Are you sure you want to DELETE " & strStartDate & " from this price plan [" & cmbPrice.Text & "] for ALL Currencies ?", vbYesNoCancel, "Deleting Date(s) - All Currencies") = vbYes Then
                    For i = grdEdit.rowsel To grdEdit.row Step -1
                        txtSQL$ = "DELETE FROM dbo.package_price WHERE package_id = " & Me.Tag & " AND price_config_id = " & Val(cmbPrice.ItemData(cmbPrice.ListIndex)) & " AND sale_code = '" & cmbPromo.Text & "' AND start_date = CONVERT(datetime, '" & Trim(Left(grdEdit.TextArray(i * grdEdit.Cols + 1), InStr(grdEdit.TextArray(i * grdEdit.Cols + 1), "-") - 1)) & "') AND end_date = CONVERT(datetime, '" & Trim(Right(grdEdit.TextArray(i * grdEdit.Cols + 1), Len(grdEdit.TextArray(i * grdEdit.Cols + 1)) - InStr(grdEdit.TextArray(i * grdEdit.Cols + 1), "-") - 1)) & "')"
                        If chkShare.Value = vbChecked Then
                            txtSQL$ = txtSQL$ & " AND share_type = 1"
                        Else
                            txtSQL$ = txtSQL$ & " AND share_type = 0"
                        End If
                        If ATTEMPT(0, TRANSACTION, txtSQL$, False) >= 0 Then
                            If grdEdit.Rows = 2 Then
                                Call grdEdit.clear
                            Else
                                grdEdit.RemoveItem (grdEdit.row)    'removes the item from grdCnt
                            End If
                            Call loadPrices
                        End If
                    Next i
                End If
            End If
        End If
    
    Case 8:     'Modify Date(s)
        If grdEdit.row < 1 Then Exit Sub
        If grdEdit.Text = "" Then Exit Sub
        If Trim(grdEdit.TextMatrix(1, 1)) = "" Then Exit Sub
        
        If grdEdit.TextArray(grdEdit.row * grdEdit.Cols + 1) = "" Then
            Call MsgBox("Only adult rows may be modified.  Please choose a row containing an Adult Pax Type.", vbExclamation, GetAppTitle)
            Exit Sub
        Else
            If lbl(1).Tag = 1 Then
                gCHANGE = False
                stDate = Format(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + 1), "mm/d/yyyy")
                x = fGetDate("Enter package price start date", stDate)
                If Len(x) > 0 Then
                    txtSQL$ = "UPDATE dbo.package_price SET start_date = '" & _
                        Format(x, "dd mmm yyyy") & "', end_date = '" & _
                        Format(x, "dd mmm yyyy") & "' WHERE package_id = " & Me.Tag & _
                        " AND start_date = CONVERT(datetime, '" & stDate & "')"
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) > 0 Then
                        Call loadPrices
                    End If
                End If
            Else
                gCHANGE = False
                stDate = Format(Left(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + 1), InStr(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + 1), "-") - 1), gDateFmt)
                endDate = Format(Right(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + 1), Len(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + 1)) - InStr(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + 1), "-") - 1), gDateFmt)
                LoadVBForm frmAddDep
                frmAddDep.lbl(1).Tag = 2
                frmAddDep.dtPick(0).Value = Format(Left(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + 1), InStr(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + 1), "-") - 1), gDateFmt)
                frmAddDep.dtPick(0).Tag = Format(Left(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + 1), InStr(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + 1), "-") - 1), gDateFmt)
                frmAddDep.dtPick(1).Value = Format(Right(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + 1), Len(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + 1)) - InStr(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + 1), "-") - 1), gDateFmt)
                frmAddDep.dtPick(1).Tag = Format(Right(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + 1), Len(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + 1)) - InStr(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + 1), "-") - 1), gDateFmt)
                frmAddDep.Tag = Me.Tag
                gMODIFY = True
                frmAddDep.Show vbModal
                If gCHANGE Then
                    txtSQL$ = "UPDATE dbo.package_price SET start_date = '" & Format(frmAddDep.dtPick(0).Value, gDateFmt) & _
                        "', end_date = '" & Format(frmAddDep.dtPick(1).Value, gDateFmt) & "', days_of_week = '" & frmAddDep.lbl(0).Tag & _
                        "' WHERE package_id = " & Me.Tag & _
                        " AND price_config_id = " & Val(cmbPrice.ItemData(cmbPrice.ListIndex)) & _
                        " AND sale_curr = '" & Left(Trim(cmbCurr.Text), 3) & _
                        "' AND sale_code = '" & Trim(cmbPromo.Text) & _
                        "' AND start_date = CONVERT(datetime, '" & Format(stDate, gDateFmt) & _
                        "') AND end_date = CONVERT(datetime, '" & Format(endDate, gDateFmt) & "')"
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) > 0 Then
                        Call loadPrices
                    End If
                    Unload frmAddDep
                    Set frmAddDep = Nothing
                End If
            End If
        End If
    Case 10: 'modify sale status
        If grdEdit.row < 1 Then Exit Sub
        If Trim(grdEdit.TextMatrix(1, 1)) = "" Then Exit Sub
        
        txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'PACKAGE SALE STATUS' AND id > 0"
        LoadVBForm frmCmbSelect
        frmCmbSelect.cmb.Tag = txtSQL$
        frmCmbSelect.Caption = "Select Package Sale Status"
        frmCmbSelect.lbl(0).Caption = "Package Sale Status"
        frmCmbSelect.Show vbModal
        If frmCmbSelect.Tag = 1 Then
            j = frmCmbSelect.cmb.ItemData(frmCmbSelect.cmb.ListIndex)
            sstat = frmCmbSelect.cmb.Text
            Unload frmCmbSelect
            Set frmCmbSelect = Nothing
            For i = grdEdit.row To grdEdit.rowsel
                grdEdit.TextMatrix(i, 22) = sstat
                grdEdit.TextMatrix(i, 23) = j
            Next i
            flemnu(0).enabled = True
            btnsel(0).enabled = True
        Else
            Unload frmCmbSelect
            Set frmCmbSelect = Nothing
            Exit Sub
        End If
        
    End Select
    
End Sub
Private Sub optSort_Click(Index As Integer)
    If cmbPrice.ListIndex < 0 Then Exit Sub
    Call loadPrices
End Sub
Private Sub rndmnu_Click(Index As Integer)
Dim iDig As Integer
Dim inum As Currency
Dim i As Integer
Dim rcom$
Dim m   As VbMsgBoxResult
Dim cib As New clsInputBox

    If grdEdit.col = 8 Or grdEdit.col = 9 Then 'land price, air_price
        txtItem.Move 260, 1000
        txtItem.ZOrder 1
        
        Select Case Index
        Case 0: 'round up
            With cib
                .BoxCaption = "Round To"
                .BoxPromptText = "Please insert number you want to round UP to the nearest [0 - 9]:"
                .BoxDataType = ibxInteger
                .ShowDataTypeDescription = False
                .NumericMax = 9
                .NumericMin = 0
                .UseNumericRange = True
                .InputBoxValue "", rcom$, m
           End With
            If m <> vbCancel Then
                iDig = CInt(rcom$)
            Else
                Exit Sub
            End If
            If grdEdit.rowsel = grdEdit.row And grdEdit.ColSel = grdEdit.col Then
                inum = Round((grdEdit.TextMatrix(grdEdit.row, grdEdit.col)), 0)
                grdEdit.TextMatrix(grdEdit.row, grdEdit.col) = Format(roundingUP(inum, iDig), "0.00")
                If grdEdit.col = 8 Then
                    grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col + 2) = Format(Val(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col)) + Val(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col + 1)), "0.00")
                ElseIf grdEdit.col = 9 Then
                    grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col + 1) = Format(Val(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col)) + Val(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col - 1)), "0.00")
                End If
            Else
                If grdEdit.row < grdEdit.rowsel Then
                    For i = grdEdit.row To grdEdit.rowsel
                        inum = Round((grdEdit.TextMatrix(i, grdEdit.col)), 0)
                        grdEdit.TextMatrix(i, grdEdit.col) = Format(roundingUP(inum, iDig), "0.00")
                        If grdEdit.col = 8 Then
                            grdEdit.TextArray(i * grdEdit.Cols + grdEdit.col + 2) = Format(Val(grdEdit.TextArray(i * grdEdit.Cols + grdEdit.col)) + Val(grdEdit.TextArray(i * grdEdit.Cols + grdEdit.col + 1)), "0.00")
                        ElseIf grdEdit.col = 9 Then
                            grdEdit.TextArray(i * grdEdit.Cols + grdEdit.col + 1) = Format(Val(grdEdit.TextArray(i * grdEdit.Cols + grdEdit.col)) + Val(grdEdit.TextArray(i * grdEdit.Cols + grdEdit.col - 1)), "0.00")
                        End If
                    Next i
                Else
                    For i = grdEdit.rowsel To grdEdit.row Step -1
                        inum = Round((grdEdit.TextMatrix(i, grdEdit.col)), 0)
                        grdEdit.TextMatrix(i, grdEdit.col) = Format(roundingUP(inum, iDig), "0.00")
                        If grdEdit.col = 8 Then
                            grdEdit.TextArray(i * grdEdit.Cols + grdEdit.col + 2) = Format(Val(grdEdit.TextArray(i * grdEdit.Cols + grdEdit.col)) + Val(grdEdit.TextArray(i * grdEdit.Cols + grdEdit.col + 1)), "0.00")
                        ElseIf grdEdit.col = 9 Then
                            grdEdit.TextArray(i * grdEdit.Cols + grdEdit.col + 1) = Format(Val(grdEdit.TextArray(i * grdEdit.Cols + grdEdit.col)) + Val(grdEdit.TextArray(i * grdEdit.Cols + grdEdit.col - 1)), "0.00")
                        End If
                    Next i
                End If
            End If
        Case 1: 'round to nearest
            With cib
                .BoxCaption = "Round To Nearest"
                .BoxPromptText = "Please insert number you want to round to the nearest:"
                .BoxDataType = ibxInteger
                .ShowDataTypeDescription = False
                .UseNumericRange = True
                .NumericMax = 10
                .NumericMin = 1
                .InputBoxValue "", iDig, m
            End With
            If m <> vbCancel Then
                If grdEdit.rowsel = grdEdit.row And grdEdit.ColSel = grdEdit.col Then
                    inum = Round(grdEdit.TextMatrix(grdEdit.row, grdEdit.col), 0)
                    grdEdit.TextMatrix(grdEdit.row, grdEdit.col) = Format(Rounding(inum, iDig), "0.00")
                    If grdEdit.col = 8 Then
                        grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col + 2) = Format(Val(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col)) + Val(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col + 1)), "0.00")
                    ElseIf grdEdit.col = 9 Then
                        grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col + 1) = Format(Val(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col)) + Val(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col - 1)), "0.00")
                    End If
                Else
                    If grdEdit.row < grdEdit.rowsel Then
                        For i = grdEdit.row To grdEdit.rowsel
                            inum = Round(grdEdit.TextMatrix(i, grdEdit.col), 0)
                            grdEdit.TextMatrix(i, grdEdit.col) = Format(Rounding(inum, iDig), "0.00")
                            If grdEdit.col = 8 Then
                                grdEdit.TextArray(i * grdEdit.Cols + grdEdit.col + 2) = Format(Val(grdEdit.TextArray(i * grdEdit.Cols + grdEdit.col)) + Val(grdEdit.TextArray(i * grdEdit.Cols + grdEdit.col + 1)), "0.00")
                            ElseIf grdEdit.col = 9 Then
                                grdEdit.TextArray(i * grdEdit.Cols + grdEdit.col + 1) = Format(Val(grdEdit.TextArray(i * grdEdit.Cols + grdEdit.col)) + Val(grdEdit.TextArray(i * grdEdit.Cols + grdEdit.col - 1)), "0.00")
                            End If
                        Next i
                    Else
                        For i = grdEdit.rowsel To grdEdit.row Step -1
                            inum = Round(grdEdit.TextMatrix(i, grdEdit.col), 0)
                            grdEdit.TextMatrix(i, grdEdit.col) = Format(Rounding(inum, iDig), "0.00")
                            If grdEdit.col = 8 Then
                                grdEdit.TextArray(i * grdEdit.Cols + grdEdit.col + 2) = Format(Val(grdEdit.TextArray(i * grdEdit.Cols + grdEdit.col)) + Val(grdEdit.TextArray(i * grdEdit.Cols + grdEdit.col + 1)), "0.00")
                            ElseIf grdEdit.col = 9 Then
                                grdEdit.TextArray(i * grdEdit.Cols + grdEdit.col + 1) = Format(Val(grdEdit.TextArray(i * grdEdit.Cols + grdEdit.col)) + Val(grdEdit.TextArray(i * grdEdit.Cols + grdEdit.col - 1)), "0.00")
                            End If
                        Next i
                    End If
                End If
            End If
        Case 2: 'round to nearest dollar
            If grdEdit.rowsel = grdEdit.row And grdEdit.ColSel = grdEdit.col Then
                grdEdit.TextMatrix(grdEdit.row, grdEdit.col) = Format(Round(grdEdit.TextMatrix(grdEdit.row, grdEdit.col), 0), "0.00")
                If grdEdit.col = 8 Then
                    grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col + 2) = Format(Val(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col)) + Val(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col + 1)), "0.00")
                ElseIf grdEdit.col = 9 Then
                    grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col + 1) = Format(Val(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col)) + Val(grdEdit.TextArray(grdEdit.row * grdEdit.Cols + grdEdit.col - 1)), "0.00")
                End If
            Else
                If grdEdit.row < grdEdit.rowsel Then
                    For i = grdEdit.row To grdEdit.rowsel
                        grdEdit.TextMatrix(i, grdEdit.col) = Format(Round(grdEdit.TextMatrix(i, grdEdit.col), 0), "0.00")
                        If grdEdit.col = 8 Then
                            grdEdit.TextArray(i * grdEdit.Cols + grdEdit.col + 2) = Format(Val(grdEdit.TextArray(i * grdEdit.Cols + grdEdit.col)) + Val(grdEdit.TextArray(i * grdEdit.Cols + grdEdit.col + 1)), "0.00")
                        ElseIf grdEdit.col = 9 Then
                            grdEdit.TextArray(i * grdEdit.Cols + grdEdit.col + 1) = Format(Val(grdEdit.TextArray(i * grdEdit.Cols + grdEdit.col)) + Val(grdEdit.TextArray(i * grdEdit.Cols + grdEdit.col - 1)), "0.00")
                        End If
                    Next i
                Else
                    For i = grdEdit.rowsel To grdEdit.row Step -1
                        grdEdit.TextMatrix(i, grdEdit.col) = Format(Round(grdEdit.TextMatrix(i, grdEdit.col), 0), "0.00")
                        If grdEdit.col = 8 Then
                            grdEdit.TextArray(i * grdEdit.Cols + grdEdit.col + 2) = Format(Val(grdEdit.TextArray(i * grdEdit.Cols + grdEdit.col)) + Val(grdEdit.TextArray(i * grdEdit.Cols + grdEdit.col + 1)), "0.00")
                        ElseIf grdEdit.col = 9 Then
                            grdEdit.TextArray(i * grdEdit.Cols + grdEdit.col + 1) = Format(Val(grdEdit.TextArray(i * grdEdit.Cols + grdEdit.col)) + Val(grdEdit.TextArray(i * grdEdit.Cols + grdEdit.col - 1)), "0.00")
                        End If
                    Next i
                End If
            End If
        End Select
    End If
    bFlag = True
    flemnu(0).enabled = True
    btnsel(0).enabled = True
End Sub
Private Sub txtitem_Change()
Dim i As Integer
Dim j As Integer
            
    If grdEdit.rowsel = grdEdit.row And grdEdit.ColSel = grdEdit.col Then
        If grdEdit.Text <> txtItem.Text Then
            gCHANGE = True
            flemnu(0).enabled = True
            btnsel(0).enabled = True
            cmbPrice.enabled = False
        End If
    Else
        For i = grdEdit.row To grdEdit.rowsel
            For j = grdEdit.col To grdEdit.ColSel
                
                If j = 4 Or j = 6 Or j = 8 Or j = 11 Or j = 12 Or j = 13 Or j = 14 Or j = 19 Or j = 20 Or j = 21 Then
                
                
                    If j = 19 Or j = 20 Or j = 21 Then
                        If UCase(txtItem.Text) = "Y" Then
                            grdEdit.TextMatrix(i, j) = "Y"
                        ElseIf UCase(txtItem.Text) = "N" Then
                            grdEdit.TextMatrix(i, j) = "N"
                        Else
                            grdEdit.TextMatrix(i, j) = grdEdit.Text
                        End If
                    Else
                        If j = 4 Or j = 8 Or j = 14 Then
                            grdEdit.TextMatrix(i, j) = Format(txtItem.Text, "0.00")
                        Else
                            grdEdit.TextMatrix(i, j) = txtItem.Text
                        End If
                    End If
                                
                    grdEdit.CellAlignment = flexAlignRightCenter
                    
                    Select Case j
                    Case 4:
                        grdEdit.TextArray(i * grdEdit.Cols + j + 7) = Format(grdEdit.TextArray(i * grdEdit.Cols + j) * (1 + (grdEdit.TextArray(i * grdEdit.Cols + j + 2) / 100)), "0.00")
                        grdEdit.TextArray(i * grdEdit.Cols + j + 9) = Format(grdEdit.TextArray(i * grdEdit.Cols + j) * (1 + (grdEdit.TextArray(i * grdEdit.Cols + j + 2) / 100)), "0.00")
                        
                    'Case 5:
                    '    grdEdit.TextArray(i * grdEdit.Cols + j + 4) = Format(grdEdit.TextArray(i * grdEdit.Cols + j) * (1 + (grdEdit.TextArray(i * grdEdit.Cols + j + 2) / 100)), "0.00")
                    '    grdEdit.TextArray(i * grdEdit.Cols + j + 5) = Format(Val(grdEdit.TextArray(i * grdEdit.Cols + j + 3)) + Val(grdEdit.TextArray(i * grdEdit.Cols + j + 4)), "0.00")
                        
                    Case 6:
                        grdEdit.TextArray(i * grdEdit.Cols + j + 2) = Format(grdEdit.TextArray(i * grdEdit.Cols + j - 2) * (1 + (grdEdit.TextArray(i * grdEdit.Cols + j) / 100)), "0.00")
                        grdEdit.TextArray(i * grdEdit.Cols + j + 4) = Format(Val(grdEdit.TextArray(i * grdEdit.Cols + j + 2)) + Val(grdEdit.TextArray(i * grdEdit.Cols + j + 3)), "0.00")
                                        
                    'Case 7:
                    '    grdEdit.TextArray(i * grdEdit.Cols + j + 2) = Format(grdEdit.TextArray(i * grdEdit.Cols + j - 2) * (1 + (grdEdit.TextArray(i * grdEdit.Cols + j) / 100)), "0.00")
                    '    grdEdit.TextArray(i * grdEdit.Cols + j + 3) = Format(Val(grdEdit.TextArray(i * grdEdit.Cols + j + 1)) + Val(grdEdit.TextArray(i * grdEdit.Cols + j + 2)), "0.00")
                        
                    Case 8:
                        grdEdit.TextArray(i * grdEdit.Cols + j + 2) = Format(Val(grdEdit.TextArray(i * grdEdit.Cols + j)) + Val(grdEdit.TextArray(i * grdEdit.Cols + j + 1)), "0.00")
                        
                    'Case 9:
                    '    grdEdit.TextArray(i * grdEdit.Cols + j + 1) = Format(Val(grdEdit.TextArray(i * grdEdit.Cols + j)) + Val(grdEdit.TextArray(i * grdEdit.Cols + j - 1)), "0.00")
                        
                    End Select
                    If grdEdit.TextMatrix(i, j) <> txtItem.Text Then
                        gCHANGE = True
                        flemnu(0).enabled = True
                        btnsel(0).enabled = True
                        cmbPrice.enabled = False
                        txtItem.ZOrder 1
                    End If
                End If
            Next j
        Next i
    End If
        
End Sub
Private Sub txtItem_GotFocus()
    txtItem.SelStart = 0
    txtItem.SelLength = Len(txtItem)
End Sub
Private Sub txtitem_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = vbKeyLeft Then
        If grdEdit.col > grdEdit.FixedCols + 2 Then
            grdEdit.col = grdEdit.col - 1
        End If
    ElseIf KeyCode = vbKeyRight Then
        If grdEdit.col < grdEdit.Cols - 1 Then
            grdEdit.col = grdEdit.col + 1
        End If
    ElseIf KeyCode = vbKeyDown Then
        If grdEdit.row < grdEdit.Rows - 1 Then
            grdEdit.row = grdEdit.row + 1
        End If
    ElseIf KeyCode = vbKeyUp Then
        If grdEdit.row > grdEdit.FixedRows Then
            grdEdit.row = grdEdit.row - 1
        End If
    End If
    
End Sub
Private Sub txtItem_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then grdEdit_LeaveCell
    
    'Allow Backspace key
    If KeyAscii = 8 Then
        Exit Sub
    End If
    
    If currentColumn = 4 Or currentColumn = 6 Or currentColumn = 8 Or currentColumn = 11 Or currentColumn = 12 Or currentColumn = 13 Or currentColumn = 14 Then
        'Do not allow more than 1 . character
        If KeyAscii = 46 And charCount(txtItem.Text, Chr$(KeyAscii)) > 0 Then KeyAscii = 0

        'Allow only numbers between 0 and 9 and .
        If KeyAscii = 46 Then
            Exit Sub
        End If
        If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
    ElseIf currentColumn = 19 Or currentColumn = 20 Or currentColumn = 21 Then
        'If Len(txtItem.Text) > 0 Then KeyAscii = 0
        If KeyAscii = 78 Or KeyAscii = 110 Or KeyAscii = 89 Or KeyAscii = 121 Then
            'txtItem.Text = UCase(Chr$(KeyAscii))
            'grdEdit.Text = txtItem.Text
            Exit Sub
        Else
            KeyAscii = 0
        End If
    Else
        KeyAscii = 0
    End If
    
End Sub
Private Sub loadPricePlan()
Dim txtSQL$

    'Load Price Plans
    If cmbCurr.ListIndex >= 0 Then
        cmbPrice.clear
        txtSQL$ = "SELECT DISTINCT price_config_id, CONVERT(varchar(3), price_config_id) + '. ' + price_desc FROM dbo.package_price (nolock) WHERE package_id = " & Me.Tag & " AND guest_config_id > 0 AND sale_curr = '" & Left(Trim(cmbCurr.Text), 3) & "' ORDER BY price_config_id"
        Call LoadBox(cmbPrice, txtSQL$, 0)
    End If
    
    'Load Promotion Codes
    If cmbCurr.ListIndex >= 0 And cmbPrice.ListIndex >= 0 Then
        cmbPromo.clear
        txtSQL$ = "SELECT DISTINCT 0, sale_code FROM dbo.package_price (nolock) WHERE package_id =" & Me.Tag & " AND price_config_id = " & cmbPrice.ItemData(cmbPrice.ListIndex) & " AND sale_curr = '" & Trim(Split(cmbCurr.Text, "-")(0)) & "'"
        Call LoadBox(cmbPromo, txtSQL$, 0)
    
        'Load Share Type
        txtSQL$ = "SELECT DISTINCT share_type FROM dbo.package_price (nolock) WHERE package_id = " & Me.Tag & " AND guest_config_id > 0 AND sale_curr = '" & Left(Trim(cmbCurr.Text), 3) & "' AND price_config_id = " & cmbPrice.ItemData(cmbPrice.ListIndex)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            chkShare.Value = RECSET(0)("share_type")
        End If
    
        Call loadPrices
    End If
    
End Sub


