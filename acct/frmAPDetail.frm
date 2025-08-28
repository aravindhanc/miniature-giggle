VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmAPDetail 
   Caption         =   "Split Transaction"
   ClientHeight    =   6990
   ClientLeft      =   300
   ClientTop       =   1080
   ClientWidth     =   10710
   LinkTopic       =   "Form1"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   6990
   ScaleWidth      =   10710
   Begin VB.TextBox txtInfo 
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      ForeColor       =   &H000000FF&
      Height          =   735
      Left            =   6960
      MultiLine       =   -1  'True
      TabIndex        =   35
      Top             =   5520
      Width           =   2895
   End
   Begin VB.Frame fraApply 
      Caption         =   "Apply To"
      Height          =   735
      Left            =   120
      TabIndex        =   32
      Top             =   120
      Width           =   3135
      Begin VB.OptionButton optApply 
         Caption         =   "Reservation"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   0
         Tag             =   "B"
         Top             =   280
         Value           =   -1  'True
         Width           =   1335
      End
      Begin VB.OptionButton optApply 
         Caption         =   "Miscellaneous"
         Height          =   255
         Index           =   1
         Left            =   1680
         TabIndex        =   1
         Tag             =   "M"
         Top             =   280
         Width           =   1335
      End
   End
   Begin MSFlexGridLib.MSFlexGrid grd 
      Height          =   2175
      Left            =   120
      TabIndex        =   14
      Top             =   3000
      Width           =   10455
      _ExtentX        =   18441
      _ExtentY        =   3836
      _Version        =   393216
      FocusRect       =   2
      SelectionMode   =   1
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&OK"
      Height          =   375
      Index           =   0
      Left            =   7080
      TabIndex        =   30
      Top             =   6600
      Width           =   1095
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Cancel"
      Height          =   375
      Index           =   1
      Left            =   8640
      TabIndex        =   31
      Top             =   6600
      Width           =   1095
   End
   Begin VB.TextBox txtItem 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   5
      Left            =   4920
      MaxLength       =   30
      TabIndex        =   18
      TabStop         =   0   'False
      Top             =   6120
      Width           =   1305
   End
   Begin VB.TextBox txtItem 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   4
      Left            =   1320
      TabIndex        =   17
      Top             =   6120
      Width           =   1545
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   2
      Left            =   7320
      TabIndex        =   5
      Top             =   720
      Width           =   1665
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
      Height          =   255
      Index           =   1
      Left            =   7680
      TabIndex        =   22
      TabStop         =   0   'False
      Top             =   0
      Width           =   1305
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
      Height          =   255
      Index           =   0
      Left            =   7680
      TabIndex        =   20
      TabStop         =   0   'False
      Top             =   360
      Width           =   1305
   End
   Begin VB.Frame fraCost 
      Caption         =   "Cost Detail"
      Height          =   1815
      Left            =   120
      TabIndex        =   25
      Top             =   1200
      Width           =   9735
      Begin VB.ComboBox cmbContractType 
         Height          =   315
         Left            =   1080
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   240
         Width           =   3735
      End
      Begin VB.ComboBox cmbTourClass 
         Enabled         =   0   'False
         Height          =   315
         Left            =   6000
         Style           =   2  'Dropdown List
         TabIndex        =   11
         Top             =   960
         Width           =   3495
      End
      Begin VB.ComboBox cmbTourMarket 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1080
         Style           =   2  'Dropdown List
         TabIndex        =   10
         Top             =   960
         Width           =   3735
      End
      Begin VB.ComboBox cmbPckgType 
         Enabled         =   0   'False
         Height          =   315
         Left            =   6000
         Style           =   2  'Dropdown List
         TabIndex        =   9
         Top             =   600
         Width           =   3495
      End
      Begin VB.ComboBox cmbBrand 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1080
         Style           =   2  'Dropdown List
         TabIndex        =   8
         Top             =   600
         Width           =   3735
      End
      Begin VB.TextBox txtTour 
         Height          =   285
         Index           =   1
         Left            =   2880
         TabIndex        =   13
         Top             =   1440
         Width           =   1455
      End
      Begin VB.TextBox txtTour 
         Height          =   285
         Index           =   0
         Left            =   1080
         TabIndex        =   12
         Top             =   1440
         Width           =   1095
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Cost Type:"
         Height          =   195
         Index           =   13
         Left            =   120
         TabIndex        =   42
         Top             =   300
         Width           =   765
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Tour Class:"
         Height          =   195
         Index           =   12
         Left            =   4920
         TabIndex        =   41
         Top             =   960
         Width           =   795
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Tour Market:"
         Height          =   195
         Index           =   11
         Left            =   120
         TabIndex        =   40
         Top             =   960
         Width           =   915
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Product Type:"
         Height          =   195
         Index           =   10
         Left            =   4920
         TabIndex        =   39
         Top             =   600
         Width           =   1005
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Brand:"
         Height          =   195
         Index           =   9
         Left            =   120
         TabIndex        =   38
         Top             =   600
         Width           =   465
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Group:"
         Height          =   195
         Index           =   8
         Left            =   2280
         TabIndex        =   34
         Top             =   1440
         Width           =   480
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Tour #:"
         Height          =   195
         Index           =   7
         Left            =   480
         TabIndex        =   33
         Top             =   1440
         Width           =   525
      End
   End
   Begin VB.ComboBox cmbDesc 
      Height          =   315
      Left            =   1320
      TabIndex        =   16
      Tag             =   "description"
      Text            =   "cmbDesc"
      Top             =   5760
      Width           =   4935
   End
   Begin VB.CommandButton cmdAudit 
      Caption         =   "Auto &Fill"
      Height          =   255
      Left            =   9120
      TabIndex        =   6
      Top             =   720
      Width           =   855
   End
   Begin VB.Frame fraBooking 
      Caption         =   "Effect on Reservation"
      Height          =   735
      Left            =   3360
      TabIndex        =   24
      Top             =   120
      Width           =   3135
      Begin VB.OptionButton optBooking 
         Caption         =   "Refund"
         Height          =   255
         Index           =   2
         Left            =   960
         TabIndex        =   3
         Tag             =   "R"
         Top             =   280
         Width           =   855
      End
      Begin VB.OptionButton optBooking 
         Caption         =   "Cost"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   2
         Tag             =   "P"
         Top             =   280
         Value           =   -1  'True
         Width           =   735
      End
      Begin VB.OptionButton optBooking 
         Caption         =   "Notation"
         Height          =   255
         Index           =   1
         Left            =   1920
         TabIndex        =   4
         Tag             =   "N"
         Top             =   280
         Width           =   975
      End
   End
   Begin VB.ComboBox cmbAcct 
      Height          =   315
      Left            =   1320
      TabIndex        =   15
      Tag             =   "account_number"
      Text            =   "cmbAcct"
      Top             =   5400
      Width           =   4935
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000005&
      Index           =   1
      X1              =   120
      X2              =   9960
      Y1              =   1080
      Y2              =   1080
   End
   Begin VB.Line Line2 
      Index           =   0
      X1              =   240
      X2              =   9960
      Y1              =   1080
      Y2              =   1080
   End
   Begin VB.Label lblCur 
      Alignment       =   2  'Center
      ForeColor       =   &H000000FF&
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   37
      Top             =   6120
      Width           =   375
   End
   Begin VB.Label lblCur 
      Alignment       =   1  'Right Justify
      ForeColor       =   &H000000FF&
      Height          =   255
      Index           =   0
      Left            =   3120
      TabIndex        =   36
      Top             =   6120
      Width           =   375
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000014&
      Index           =   1
      X1              =   120
      X2              =   9960
      Y1              =   6480
      Y2              =   6480
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   120
      X2              =   8280
      Y1              =   6480
      Y2              =   6480
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Account:"
      Height          =   255
      Index           =   3
      Left            =   480
      TabIndex        =   26
      Top             =   5400
      Width           =   735
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Transaction:"
      Height          =   255
      Index           =   1
      Left            =   6600
      TabIndex        =   21
      Top             =   0
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Split Number:"
      Height          =   255
      Index           =   0
      Left            =   6600
      TabIndex        =   19
      Top             =   360
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Descri&ption:"
      Height          =   255
      Index           =   4
      Left            =   240
      TabIndex        =   27
      Top             =   5760
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "A&mount:"
      Height          =   255
      Index           =   5
      Left            =   600
      TabIndex        =   28
      Top             =   6120
      Width           =   615
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Amount:"
      Height          =   255
      Index           =   6
      Left            =   4200
      TabIndex        =   29
      Top             =   6120
      Width           =   615
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Res #:"
      Height          =   255
      Index           =   2
      Left            =   6600
      TabIndex        =   23
      Top             =   720
      Width           =   615
   End
End
Attribute VB_Name = "frmAPDetail"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Boolean
Dim fx      As Integer
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long
Public Sub LoadAcct()
Dim txtSQL$
    txtSQL$ = "SELECT account_number, account_number + '-' + description as acc_no FROM gl WHERE company_code = " & Forms(fx).cmbComp.ItemData(Forms(fx).cmbComp.ListIndex) & " AND active = 1 ORDER BY acc_no"
    Call LoadBox(cmbAcct, txtSQL, -1)
    If Len(gAPCostBM) > 0 And gMODIFYITEM = False Then
        Call ChooseText_wDash(cmbAcct, gAPCostBM)
    End If
End Sub
Private Sub btnsel_Click(Index As Integer)
Dim txtSQL$

    Select Case Index
    Case 0:     'save
        If Validate_Data = True Then
            
            'If paying a cost against a reservation then validate that the user has selected a resource from the grid
            If optApply(0).Value = True And optBooking(0).Value = True Then
                If grd.rowsel <= 0 Or Trim$(UCase$(grd.TextMatrix(grd.rowsel, 6))) = "YES" Or Trim$(UCase$(grd.TextMatrix(grd.rowsel, 6))) = "" Then
                    MsgBox "Please select a resource from the reservation that is not paid.", vbInformation, GetAppTitle
                    Exit Sub
                End If
            End If

            If optApply(0).Value = True Then
                If Len(Trim$(txtItem(2).Text)) < 1 Or Len(Trim$(txtItem(5).Text)) < 1 Then
                    MsgBox "You must enter a reference number and amount before saving.", vbInformation, GetAppTitle
                    Exit Sub
                End If
            End If
            
            If cmbAcct.ListIndex = -1 Then
                MsgBox "You must enter an account number before recording.", vbInformation, GetAppTitle
                cmbAcct.SetFocus
                Exit Sub
            End If
            
            If trans_ref.cust_sup_id <= 0 And Val(txtItem(0).Text) = 1 And optApply(0).Value = True And optBooking(0).Value = True And Val(grd.TextMatrix(grd.row, 13)) > 0 Then   'Split 1
                txtSQL$ = "SELECT supplier_id, name, bil_address_1, bil_address_2, bil_address_3, bil_city + ', ' + state + ' ' + bil_zip AS bil_address_4  FROM supplier_billing_view WHERE supplier_id = " & grd.TextMatrix(grd.row, 13)
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    trans_ref.cust_sup = "S"
                    trans_ref.cust_sup_id = RECSET(0).fields(0).Value
                    trans_ref.Name = Format(RECSET(0).fields(1).Value)
                    Forms(fx).txtRef.Text = trans_ref.Name
                    trans_ref.address_1 = Format(RECSET(0).fields(2).Value)
                    trans_ref.address_2 = Format(RECSET(0).fields(3).Value)
                    trans_ref.address_3 = Format(RECSET(0).fields(4).Value)
                    trans_ref.address_4 = Format(RECSET(0).fields(5).Value) 'KC MOD90
                End If
            End If
        Else
            Exit Sub
        End If
        gCHANGEITEM = True
        Me.Hide
        
    Case 1:     'cancel
        gCHANGEITEM = False
        Unload Me
        
    End Select
    
End Sub
Private Sub cmbAcct_Click()
    If Not Loading Then btnsel(0).enabled = True
End Sub
Private Sub cmbAcct_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        cmbAcct_LostFocus
    End If
End Sub
Private Sub cmbAcct_LostFocus()
    If cmbAcct.ListIndex = -1 Then
        If cmbAcct.Text = "" Then Exit Sub
        Call ChooseText_wDash(cmbAcct, cmbAcct.Text)
    End If
End Sub
Private Sub cmbDesc_Change()
    If Not Loading Then btnsel(0).enabled = True
End Sub
Private Sub cmdAudit_Click()
Dim txtSQL$
Dim balance As Double

    If Validate_Data = True Then
        grd.clear
        cmbDesc.clear
        If optApply(0).Value = True Then
            If Val(Trim$(txtItem(2).Text)) > 0 Then
                txtSQL$ = "SELECT trip_id, group_name, status From trip_header_view1 Where trip_id = " & Trim$(txtItem(2).Text) & " AND company_code = " & Forms(fx).cmbComp.ItemData(Forms(fx).cmbComp.ListIndex)
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    txtInfo.Text = "Res #: " & RECSET(0)("trip_id") & " - " & RECSET(0)("group_name") & "   " & "Status: " & RECSET(0)("status") & " "
                End If
            End If
    
            If optBooking(0).Value = True Then  'Cost
                'NB: Must convert detail_date to a string in the correct datetime format
                txtSQL = "SELECT 0, CONVERT(varchar(11), detail_date,106), rtrim(comments), quantity, quantity * Round(((cost * exchange) + (gst_net * exchange)),4) as costf, currency_code, paid = CASE WHEN transaction_number > 0 THEN 'YES' Else 'NO' End, transaction_number, trip_id, convert(varchar(20), detail_date,113) , supplier_type, package_id, contract_id, supplier_id, guest_config_id, room_type_id, code1, brand_id, pckg_type, tour_market_id, tour_classification_id FROM fit_trip_supplier_acct_view WHERE trip_id = " & Trim$(txtItem(2).Text) & " AND supplier_type > 0 ORDER BY comments"
                Call LoadGrid(grd, txtSQL$, "Date" & vbTab & "Reservation Items" & vbTab & "Qty" & vbTab & "Est Cost" & vbTab & "Curr." & vbTab & "Paid?" & vbTab & "Trans#" & vbTab & "Res#" & vbTab & "Date" & vbTab & "SuppType" & vbTab & "Pckg#" & vbTab & "Cont#" & vbTab & "Supp#" & vbTab & "Guest_Config" & vbTab & "Room_Type" & vbTab & "Brand" & vbTab & "PckgType" & vbTab & "TourMrkt" & vbTab & "TourClass")
               
            ElseIf optBooking(2).Value = True Then  'Refund
                txtSQL = "SELECT customer_id, name, group_name, (totPricef - totCommf - totRecf) as Balance, address_1, address_2, address_3, city + ', ' + state + ' ' + zip AS address_4 FROM trip_header_view1 WHERE trip_id = " & Trim$(txtItem(2).Text) & " ORDER BY name, group_name"
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    If txtItem(0).Text = 1 Then 'if leg=1
                        trans_ref.cust_sup = "C"
                        trans_ref.Name = RECSET(0).fields(1).Value
                        trans_ref.cust_sup_id = RECSET(0).fields(0).Value
                        Forms(fx).txtRef.Text = trans_ref.Name
                        trans_ref.address_1 = Format(RECSET(0).fields(4).Value)
                        trans_ref.address_2 = Format(RECSET(0).fields(5).Value)
                        trans_ref.address_3 = Format(RECSET(0).fields(6).Value)
                        trans_ref.address_4 = Format(RECSET(0).fields(7).Value)
                    End If
                    cmbDesc.clear
                    cmbDesc.AddItem "Refund - " & RECSET(0)("group_name")
                    cmbDesc.ListIndex = 0
                    If RECSET(0)("balance") < 0 Then
                        balance = RECSET(0)("balance") * -1
                    End If
                    txtItem(4).Text = Format(balance, "###0.00;-###0.00")
                    txtItem(5).Text = Format(balance / lbl(3).Tag, "###0.00;-###0.00")
                Else
                    Call MsgBox("Reservation not found, try again.", vbOKOnly, GetAppTitle)
                    txtItem(2).Text = ""
                    txtItem(2).SetFocus
                End If
            End If
        End If
    End If
End Sub

Private Sub Form_Activate()
Dim txtSQL$

    If Loading Then
        If optApply(0).Value = True Then
            If Val(Trim$(txtItem(2).Text)) > 0 Then
                txtSQL$ = "SELECT trip_id, group_name, status From trip_header_view1 Where trip_id = " & Trim$(txtItem(2).Text)
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    txtInfo.Text = "Res #: " & RECSET(0)("trip_id") & " - " & RECSET(0)("group_name") & vbCrLf & "Status: " & RECSET(0)("status")
                End If
            End If
        End If
        Loading = False
        lblCur(0).Caption = lblCur(0).Tag
        lblCur(1).Caption = lblCur(1).Tag
        Call optBooking_Click(0)
    End If
    
End Sub
Private Sub Form_Load()
    Dim txtSQL$
    Loading = True
    fx = LoadedFormIndex("frmAPTrans")
    cmbDesc.clear
    cmbDesc.Text = Forms(fx).txtItem(1).Text
    LoadAcct
    grd.ColAlignment(1) = 1
    
    txtSQL$ = "SELECT DISTINCT contract_type, cost_rev_desc FROM cost_revenue_allocation WHERE cost_rev_flag = 'C' AND misc_type = 0 ORDER BY cost_rev_desc"
    Call LoadBox(cmbContractType, txtSQL, 0)

    'load brand list
    txtSQL$ = "select id, description from lookup where id > 0 and type = 'BRAND TYPE' order by description"
    Call LoadBox_wText(cmbBrand, txtSQL, 0, "[None]")
    
    'load product type list
    txtSQL$ = "select id, description from lookup where id > 0 and type = 'PACKAGE TYPE' order by description"
    Call LoadBox_wText(cmbPckgType, txtSQL, 0, "[None]")
    
    'load tour market list
    txtSQL$ = "select id, description from lookup where id > 0 and type = 'TOUR MARKET TYPE' order by description"
    Call LoadBox_wText(cmbTourMarket, txtSQL, 0, "[None]")
    
    'load tour classification list
    txtSQL$ = "select id, description from lookup where id > 0 and type = 'TOUR CLASSIFICATION TYPE' order by description"
    Call LoadBox_wText(cmbTourClass, txtSQL, 0, "[None]")

    With grd
        .Cols = 21
        .ColWidth(0) = 0        '0
        .ColWidth(1) = 1000     'Date
        .ColWidth(2) = 6500     'Reservation Items
        .ColAlignment(2) = flexAlignLeftBottom
        .ColWidth(3) = 400      'Quantity
        .ColWidth(4) = 1000     'Est. Cost(foreign currency)
        .ColWidth(5) = 600      'Currency Code
        .ColWidth(6) = 500      'Paid/Unpaid
        .ColWidth(7) = 0        'Transaction# (Hidden)
        .ColWidth(8) = 0        'Res# (Hidden)
        .ColWidth(9) = 0        'Detail Date (Hidden)
        .ColWidth(10) = 0        'Supplier Type (Hidden)
        .ColWidth(11) = 0       'Package Id (Hidden)
        .ColWidth(12) = 0       'Contract Id (Hidden)
        .ColWidth(13) = 0       'Supplier Id (Hidden)
        .ColWidth(14) = 0       'Guest Config Id (Hidden)
        .ColWidth(15) = 0       'Room Type Id (Hidden)
        .ColWidth(16) = 0       'Code1 (Hidden)
        .ColWidth(17) = 0       'Brand (Hidden)
        .ColWidth(18) = 0       'Package Type (Hidden)
        .ColWidth(19) = 0       'Tour Market (Hidden)
        .ColWidth(20) = 0       'Tour Class (Hidden)
    End With
    'gCHANGEITEM = False
    
    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub grd_Click()
Dim txtSQL As String
Dim strMsg As String

    If Trim$(grd.TextMatrix(grd.row, 1)) <> "" Then
    
        'Prevention of duplicate payables
        If Val(grd.TextMatrix(grd.row, 7)) > 0 Then
            txtSQL = "select 0 as type, transaction_number, transaction_date, creator_id, check_mco, round(exchange * net, 2) as foreign_amt, currency_code, net " & _
                        " from dbo.transaction_file " & _
                        " where transaction_number = " & _
                        " isnull((select top 1 transaction_number from transaction_detail where apply_to = 'T' and ref_number = '" & Val(grd.TextMatrix(grd.row, 7)) & "'), 0)" & _
                        " UNION ALL " & _
                        " select 1 as type, transaction_number, transaction_date, creator_id, check_mco, round(exchange * net, 2) as foreign_amt, currency_code, net " & _
                        " from dbo.transaction_file " & _
                        " where transaction_number = " & Val(grd.TextMatrix(grd.row, 7)) & _
                        " order by type"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                strMsg = "Resource/Item already paid : " & vbCrLf
                Do Until RECSET(0).EOF
                    If RECSET(0)("type") = 0 Then
                        strMsg = strMsg & vbCrLf & vbCrLf & "Disbursement Details : "
                    ElseIf RECSET(0)("type") = 1 Then
                        strMsg = strMsg & vbCrLf & vbCrLf & "Payable Details : "
                    End If
                    strMsg = strMsg & vbCrLf & "Transaction# = " & CStr(RECSET(0)("transaction_number")) & _
                                    vbCrLf & "Transaction Date = " & CStr(Format(RECSET(0)("transaction_date"), gDateFmt)) & _
                                    vbCrLf & "Creator = " & RECSET(0)("creator_id") & _
                                    vbCrLf & "Chq# = " & RECSET(0)("check_mco") & _
                                    vbCrLf & "Foreign Currency Amount = " & RECSET(0)("foreign_amt") & " (" & RECSET(0)("currency_code") & ")" & _
                                    vbCrLf & "Base Currency Amount = " & CStr(RECSET(0)("net")) & " (AUD)"
                    RECSET(0).MoveNext
                Loop
                MsgBox strMsg, vbOKOnly, GetAppTitle
            End If
            Exit Sub
        Else
            txtItem(4).Text = Format(Val(grd.TextMatrix(grd.row, 4)), "###0.00;-###0.00")        'cost in foreign amount
            txtItem(5).Text = Format(Val(grd.TextMatrix(grd.row, 4)) / lbl(3).Tag, "###0.00;-###0.00")       'cost in company currency
            
            'Note : Hotel/Guide/Foreign Operator/Car Rental have been grouped into Land
            'Note : Cruise has been renamed to Sea
'            If Val(grd.TextMatrix(grd.Row, 8)) = 1 Or Val(grd.TextMatrix(grd.Row, 8)) = 3 Or Val(grd.TextMatrix(grd.Row, 8)) = 8 Or Val(grd.TextMatrix(grd.Row, 8)) = 11 Then
'                Call ChooseText(cmbContractType, "Land")
'            ElseIf Val(grd.TextMatrix(grd.Row, 8)) = 2 Then
'                Call ChooseText(cmbContractType, "Transfer")
'            ElseIf Val(grd.TextMatrix(grd.Row, 8)) = 4 Then
'                Call ChooseText(cmbContractType, "Coach")
'            ElseIf Val(grd.TextMatrix(grd.Row, 8)) = 5 Then
'                Call ChooseText(cmbContractType, "Miscellaneous")
'            ElseIf Val(grd.TextMatrix(grd.Row, 8)) = 9 Then
'                Call ChooseText(cmbContractType, "Air")
'            ElseIf Val(grd.TextMatrix(grd.Row, 8)) = 10 Then   'Cruise
'                Call ChooseText(cmbContractType, "Sea")
'            ElseIf Val(grd.TextMatrix(grd.Row, 8)) = 12 Then
'                Call ChooseText(cmbContractType, "Rail")
'            Else
'                Call ChooseText(cmbContractType, "Land")
'            End If
'            txtSQl$ = "SELECT cost_type FROM cost_allocation WHERE contract_type = " & Val(grd.TextMatrix(grd.Row, 10))
            txtSQL$ = "SELECT contract_type FROM cost_revenue_allocation WHERE cost_rev_flag = 'C' AND misc_type = 0 AND contract_type = " & Val(grd.TextMatrix(grd.row, 10))
            
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                Call ChooseItem(cmbContractType, RECSET(0)("contract_type"))
            Else
                Call ChooseItem(cmbContractType, 0)
            End If
                       
            'select brand type
            If vb6IsNull(grd.TextMatrix(grd.row, 17)) Or grd.TextMatrix(grd.row, 17) = "" Then
                Call ChooseItem(cmbBrand, 0)
            Else
                Call ChooseItem(cmbBrand, grd.TextMatrix(grd.row, 17))
            End If
            'select package type
            If vb6IsNull(grd.TextMatrix(grd.row, 18)) Or grd.TextMatrix(grd.row, 18) = "" Then
                Call ChooseItem(cmbPckgType, 0)
            Else
                Call ChooseItem(cmbPckgType, grd.TextMatrix(grd.row, 18))
            End If
            'select tour market type
            If vb6IsNull(grd.TextMatrix(grd.row, 19)) Or grd.TextMatrix(grd.row, 19) = "" Then
                Call ChooseItem(cmbTourMarket, 0)
            Else
                Call ChooseItem(cmbTourMarket, grd.TextMatrix(grd.row, 19))
            End If
            'select tour classification type
            If vb6IsNull(grd.TextMatrix(grd.row, 20)) Or grd.TextMatrix(grd.row, 20) = "" Then
                Call ChooseItem(cmbTourClass, 0)
            Else
                Call ChooseItem(cmbTourClass, grd.TextMatrix(grd.row, 20))
            End If
            cmbDesc.Text = grd.TextMatrix(grd.row, 2)
        End If
    End If
End Sub
Private Sub grd_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call grd_Click
    End If
End Sub
Private Sub optApply_Click(Index As Integer)
Dim i As Integer

    If optApply(0).Value = True Then
        fraBooking.enabled = True
        For i = 0 To 2
            optBooking(i).enabled = True
        Next i
        
        lbl(2).Caption = "Res #:"
        
        cmbContractType.enabled = True
        
    Else
        fraBooking.enabled = False
        For i = 0 To 2
            optBooking(i).enabled = False
        Next i
        
        lbl(2).Caption = "Trans #:"
        
        cmbContractType.enabled = False
        
    End If
    
    If Loading Then Exit Sub
    
    btnsel(0).enabled = True
    If optApply(0).Value = True Then
        Call optBooking_Click(0)
    Else
        cmbAcct.ListIndex = -1
    End If
    
End Sub

Private Sub optBooking_Click(Index As Integer)
    Dim txtSQL$
    If Loading Then Exit Sub
    
    btnsel(0).enabled = True
    
    If Index = 0 Then
        fraCost.enabled = True
        
        cmbContractType.enabled = True
        
    Else
        fraCost.enabled = False
        
        cmbContractType.enabled = False
        
    End If
    If Not gMODIFYITEM Then
        If optBooking(0).Value = True Then  'Or optBooking(1).Value = True Then
            'check for month closed
            txtSQL$ = "SELECT month FROM balance WHERE account_number = 'FISCAL' AND "
            txtSQL$ = txtSQL$ & " company_code = " & Forms(fx).cmbComp.ItemData(Forms(fx).cmbComp.ListIndex) & " AND"
            txtSQL$ = txtSQL$ & " fiscal_year = '" & Year(Forms(fx).dtPick(0).Value) & "'And Month = " & Month(Forms(fx).dtPick(0).Value)
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                If gAPCostBM <> "" Then
                    Call ChooseText_wDash(cmbAcct, gAPCostAM)
                End If
            Else
                If gAPCostBM <> "" Then
                    Call ChooseText_wDash(cmbAcct, gAPCostBM)
                End If
            End If
        ElseIf optBooking(1).Value = True Then
            If gAPResNot <> "" Then
                Call ChooseText_wDash(cmbAcct, gAPResNot)
            End If
        Else
            If gAPRefund <> "" Then
                Call ChooseText_wDash(cmbAcct, gAPRefund)
            End If
        End If
    End If
    
End Sub
Private Sub txtitem_Change(Index As Integer)
    If Not Loading Then btnsel(0).enabled = True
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
    Case 2:     'ref
        If KeyAscii = 13 Then
            Call cmdAudit_Click
        Else
            KeyAscii = cv.IntChar(KeyAscii)
        End If
    Case 4:
        If KeyAscii = 13 Then
            Call txtItem_LostFocus(4)
        Else
            KeyAscii = cv.DecimalChar(KeyAscii)
        End If
    End Select
    
End Sub
Private Sub txtItem_LostFocus(Index As Integer)
Dim Amt As Double
Dim cur As Double
Dim txtSQL$

    If Index = 4 Then
        If Not IsNumeric(txtItem(4).Text) Then
            'MsgBox ("Amount must be numeric.")
            Exit Sub
        Else
            Amt = txtItem(4).Text
            cur = lbl(3).Tag
            txtItem(4).Text = Format(txtItem(4).Text, "###0.00;-###0.00")
            txtItem(5).Text = Format(Amt / cur, "###0.00;-###0.00")
        End If
   End If
   
End Sub
Private Function Validate_Data() As Boolean
    Dim txtSQL$
    If optApply(0).Value = True Then
        If IsNumeric(Trim$(txtItem(2).Text)) Then
            txtSQL$ = "SELECT trip_id, company_code FROM trip_header WHERE trip_id= " & Trim$(txtItem(2).Text) & ""
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                If RECSET(0)("company_code") <> Forms(fx).cmbComp.ItemData(Forms(fx).cmbComp.ListIndex) Then
                    MsgBox "Invalid Company", vbOKOnly, GetAppTitle
                    txtItem(2).Text = ""
                    txtItem(2).SetFocus
                    Validate_Data = False
                    Exit Function
                End If
            Else
                MsgBox "This Reservation does not exist in the Database. Please check ", vbOKOnly, GetAppTitle
                txtItem(2).SetFocus
            End If
        Else
            MsgBox "Please check the Reservation Number", vbOKOnly, GetAppTitle
            Validate_Data = False
            Exit Function
        End If
    End If
    Validate_Data = True

End Function
