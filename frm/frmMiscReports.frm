VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmMiscReports 
   Caption         =   "Miscellaneous Reports"
   ClientHeight    =   9660
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11850
   Icon            =   "frmMiscReports.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   9660
   ScaleWidth      =   11850
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtQTxt 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   6960
      TabIndex        =   20
      Top             =   5160
      Visible         =   0   'False
      Width           =   255
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   5880
      Top             =   5160
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.PictureBox Picture1 
      BackColor       =   &H00FFFFFF&
      Height          =   2175
      Left            =   3480
      ScaleHeight     =   2115
      ScaleWidth      =   1935
      TabIndex        =   15
      Top             =   5280
      Width           =   1995
   End
   Begin VB.Frame Frame1 
      Height          =   5175
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9975
      Begin VB.CheckBox chkExcludeZeros 
         Caption         =   "Exclude zero costs"
         Height          =   255
         Left            =   4200
         TabIndex        =   56
         Top             =   1440
         Width           =   1815
      End
      Begin VB.TextBox txtTourSeries 
         Height          =   285
         Left            =   4200
         TabIndex        =   54
         Top             =   720
         Width           =   3855
      End
      Begin VB.TextBox txtBookingID 
         Height          =   285
         Left            =   4200
         TabIndex        =   52
         Top             =   720
         Width           =   3855
      End
      Begin VB.TextBox txtSageCodeIDList 
         Height          =   1335
         Left            =   4200
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   51
         Top             =   2880
         Width           =   3855
      End
      Begin VB.TextBox txtProductCat 
         Height          =   285
         Left            =   4200
         TabIndex        =   49
         Top             =   2280
         Width           =   1815
      End
      Begin VB.TextBox txtContractTypeList 
         Height          =   285
         Left            =   4200
         TabIndex        =   47
         Top             =   2280
         Width           =   3855
      End
      Begin VB.TextBox txtTourClassList 
         Height          =   285
         Left            =   4200
         TabIndex        =   45
         Top             =   2280
         Width           =   3855
      End
      Begin VB.TextBox txtTourMarketList 
         Height          =   285
         Left            =   4200
         TabIndex        =   43
         Top             =   2280
         Width           =   3855
      End
      Begin VB.TextBox txtPackageTypeList 
         Height          =   285
         Left            =   4200
         TabIndex        =   41
         Top             =   2280
         Width           =   3855
      End
      Begin VB.TextBox txtBrandList 
         Height          =   285
         Left            =   4200
         TabIndex        =   39
         Top             =   2280
         Width           =   3855
      End
      Begin VB.ComboBox cmbContractType 
         Height          =   315
         Left            =   4200
         TabIndex        =   34
         Text            =   "Combo1"
         Top             =   1920
         Width           =   1815
      End
      Begin VB.TextBox txtContractIDList 
         Height          =   1695
         Left            =   4200
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   32
         Top             =   2520
         Width           =   3855
      End
      Begin VB.TextBox txtCurrList 
         Height          =   1695
         Left            =   4200
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   31
         Top             =   2520
         Width           =   3855
      End
      Begin VB.TextBox txtPackageList 
         Height          =   1935
         Left            =   4200
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   29
         Top             =   2280
         Width           =   3855
      End
      Begin VB.ComboBox cmbOffice 
         Height          =   315
         Left            =   3000
         TabIndex        =   27
         Text            =   "Combo1"
         Top             =   1680
         Width           =   3015
      End
      Begin VB.TextBox txtODBCTimeout 
         Height          =   315
         Left            =   1440
         Locked          =   -1  'True
         TabIndex        =   21
         Text            =   "30"
         Top             =   4800
         Width           =   615
      End
      Begin VB.CommandButton cmdPGrid 
         Caption         =   "Export"
         Height          =   375
         Index           =   3
         Left            =   8280
         TabIndex        =   19
         Top             =   4200
         Width           =   1455
      End
      Begin VB.CommandButton cmdSelPrint 
         Caption         =   "Select Printer"
         Height          =   375
         Left            =   8280
         TabIndex        =   18
         Top             =   4680
         Width           =   1455
      End
      Begin VB.TextBox txtPrtr 
         Height          =   285
         Left            =   3960
         Locked          =   -1  'True
         TabIndex        =   16
         Top             =   4800
         Width           =   3015
      End
      Begin VB.CommandButton cmdPGrid 
         Caption         =   "Preview"
         Enabled         =   0   'False
         Height          =   375
         Index           =   1
         Left            =   8280
         TabIndex        =   7
         Top             =   2760
         Width           =   1455
      End
      Begin VB.CommandButton cmdPGrid 
         Caption         =   "Print"
         Height          =   375
         Index           =   0
         Left            =   8280
         TabIndex        =   6
         Top             =   3240
         Width           =   1455
      End
      Begin VB.TextBox txtPckg 
         Height          =   285
         Left            =   4200
         TabIndex        =   5
         Top             =   360
         Width           =   1455
      End
      Begin VB.TextBox txtContract 
         Height          =   285
         Left            =   4200
         TabIndex        =   4
         Top             =   480
         Width           =   3855
      End
      Begin VB.CommandButton cmdPGrid 
         Caption         =   "Grid"
         Height          =   375
         Index           =   2
         Left            =   8280
         TabIndex        =   3
         Top             =   3720
         Width           =   1455
      End
      Begin VB.ListBox lstQType 
         ForeColor       =   &H00800000&
         Height          =   3960
         Left            =   120
         TabIndex        =   2
         Top             =   360
         Width           =   2655
      End
      Begin VB.TextBox txtDest 
         Height          =   285
         Left            =   4200
         TabIndex        =   1
         Top             =   720
         Width           =   1455
      End
      Begin MSComCtl2.DTPicker dtpDate 
         Height          =   315
         Index           =   0
         Left            =   4200
         TabIndex        =   8
         Top             =   960
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         Format          =   88408065
         CurrentDate     =   38126
      End
      Begin MSComCtl2.DTPicker dtpDate 
         Height          =   315
         Index           =   1
         Left            =   4200
         TabIndex        =   24
         Top             =   1080
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         Format          =   88408065
         CurrentDate     =   38126
      End
      Begin VB.Label lblTourSeries 
         Caption         =   "Precursor"
         Height          =   255
         Left            =   3000
         TabIndex        =   55
         Top             =   600
         Width           =   1095
      End
      Begin VB.Label lblBooking 
         Caption         =   "Booking ID"
         Height          =   255
         Left            =   3000
         TabIndex        =   53
         Top             =   600
         Width           =   975
      End
      Begin VB.Label lblSageCodeIDList 
         Caption         =   "Sage Code's Comma Seperated"
         Height          =   975
         Left            =   3000
         TabIndex        =   50
         Top             =   3000
         Width           =   975
      End
      Begin VB.Label lblProductCat 
         Caption         =   "Product Category"
         Height          =   615
         Left            =   3000
         TabIndex        =   48
         Top             =   2280
         Width           =   1215
      End
      Begin VB.Label lblContractTypeList 
         Caption         =   "Contract Type Comma Seperated"
         Height          =   615
         Left            =   3000
         TabIndex        =   46
         Top             =   2280
         Width           =   1215
      End
      Begin VB.Label lblTourClassList 
         Caption         =   "Tour Class Comma Seperated"
         Height          =   615
         Left            =   3000
         TabIndex        =   44
         Top             =   2280
         Width           =   1215
      End
      Begin VB.Label lblTourMarketList 
         Caption         =   "Tour Market IDs Comma Seperated"
         Height          =   615
         Left            =   3000
         TabIndex        =   42
         Top             =   2280
         Width           =   1215
      End
      Begin VB.Label lblPackageTypeList 
         Caption         =   "Package Type Comma Seperated"
         Height          =   615
         Left            =   3000
         TabIndex        =   40
         Top             =   2280
         Width           =   1095
      End
      Begin VB.Label lblBrandList 
         Caption         =   "Brand Comma Seperated"
         Height          =   615
         Left            =   3000
         TabIndex        =   38
         Top             =   2280
         Width           =   975
      End
      Begin VB.Label lblEndDate 
         Caption         =   "End Date"
         Height          =   255
         Left            =   3000
         TabIndex        =   37
         Top             =   1200
         Width           =   1455
      End
      Begin VB.Label lblStartDate 
         Caption         =   "Start Date"
         Height          =   255
         Left            =   3000
         TabIndex        =   36
         Top             =   1200
         Width           =   1335
      End
      Begin VB.Label lblContractType 
         Caption         =   "Contract Type"
         Height          =   255
         Left            =   3000
         TabIndex        =   35
         Top             =   360
         Width           =   1575
      End
      Begin VB.Label lblContractIDList 
         Caption         =   "Contract ID's Comma Seperated"
         Height          =   975
         Left            =   3000
         TabIndex        =   33
         Top             =   3000
         Width           =   975
      End
      Begin VB.Label lblCurrList 
         Caption         =   "Currencies Comma Seperated"
         Height          =   615
         Left            =   3000
         TabIndex        =   30
         Top             =   3000
         Width           =   975
      End
      Begin VB.Label lblPackageList 
         Caption         =   "Package ID's Comma Seperated"
         Height          =   735
         Left            =   3000
         TabIndex        =   28
         Top             =   2280
         Width           =   1095
      End
      Begin VB.Label lblOffice 
         Caption         =   "Office"
         Height          =   255
         Left            =   3000
         TabIndex        =   26
         Top             =   1440
         Width           =   1335
      End
      Begin VB.Label lblDate 
         Caption         =   "Date"
         Height          =   255
         Index           =   1
         Left            =   3000
         TabIndex        =   25
         Top             =   1200
         Width           =   1335
      End
      Begin VB.Label Label1 
         Caption         =   "Timeout (sec)"
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   23
         Top             =   4800
         Width           =   1095
      End
      Begin MSForms.SpinButton spinODBC 
         Height          =   315
         Left            =   2160
         TabIndex        =   22
         Top             =   4800
         Width           =   615
         Size            =   "1085;556"
         Min             =   10
         Max             =   900
         Position        =   10
         SmallChange     =   10
      End
      Begin VB.Label Label2 
         Caption         =   "Current Printer"
         Height          =   255
         Left            =   2880
         TabIndex        =   17
         Top             =   4800
         Width           =   1215
      End
      Begin VB.Label lblPckg 
         Caption         =   "Package"
         Height          =   255
         Left            =   3000
         TabIndex        =   13
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label lblContract 
         Caption         =   "Contract ID"
         Height          =   255
         Left            =   3000
         TabIndex        =   12
         Top             =   600
         Width           =   1335
      End
      Begin VB.Label lblDate 
         Caption         =   "Date"
         Height          =   255
         Index           =   0
         Left            =   3000
         TabIndex        =   11
         Top             =   1080
         Width           =   1335
      End
      Begin VB.Label Label1 
         Caption         =   "Report/Query"
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   10
         Top             =   120
         Width           =   1575
      End
      Begin VB.Label lblDest 
         Caption         =   "Destination"
         Height          =   255
         Left            =   3000
         TabIndex        =   9
         Top             =   840
         Width           =   1335
      End
   End
   Begin MSDataGridLib.DataGrid grd1 
      Height          =   1815
      Left            =   120
      TabIndex        =   14
      Top             =   5280
      Width           =   2895
      _ExtentX        =   5106
      _ExtentY        =   3201
      _Version        =   393216
      HeadLines       =   1
      RowHeight       =   15
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3081
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3081
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmMiscReports"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rs          As ADODB.Recordset
Dim cpr         As New clsPrintRecordset
' KT 21/5/15 APP-915 - Add several queries to the Misc Query rpt tool user interface
' KT 13/8/15 APP-2810 - Miscellaneous Query Report Contract Cost option to run by Sage Code
' KT 13/9/16 APP-4206 - Contract Cost by Tour Series
Private Sub cmdPGrid_Click(Index As Integer)

    Dim p   As Long
    Dim b   As Boolean
    Dim f   As frmQryToText
      
'    If (Me.lstQType.ListIndex = 12 Or Me.lstQType.ListIndex = 13) And Len(Trim(txtSageCodeIDList.Text)) = 0 Then
'        MsgBox "You have to select at least one Sage Code", vbOKOnly, "Error"
'        Exit Sub
'    End If
    
    If Me.lstQType.ListIndex = 13 Then
        If Len(Trim(txtContract)) <> 0 And Len(Trim(txtBookingID.Text)) <> 0 Then
            MsgBox "You can only select Contracts or Bookings, not both", vbOKOnly, "Error"
            Exit Sub
        End If
    End If
    
    Me.Picture1.Visible = False
    Me.grd1.Visible = False
    RunQuery Me.lstQType.ListIndex
    
    Select Case Index
        Case 0
            With cpr
                .Copies = 1
                .Zoom = 90
                .MaxRecords = -1
                .Orientation = poLandscape
                .PreviewControl = Picture1
                .SendToPrinter = True
                p = .PrintRecordset(rs)
            End With
        Case 1
            Me.Picture1.Visible = True
            With cpr
                .SendToPrinter = False
                .MaxRecords = 10
                .Orientation = poLandscape
                .PreviewControl = Picture1
                p = .PrintRecordset(rs)
            End With
        Case 2
            Me.grd1.Visible = True
            Set Me.grd1.DataSource = rs
        Case 3
            Set f = New frmQryToText
            With f
                .txtQTxt = Me.txtQTxt
                .Show vbModal, Me
            End With
    End Select
End Sub

Private Sub cmdSelPrint_Click()
    On Error GoTo SP_END
    With Me.CommonDialog1
        .DialogTitle = "Select Printer"
        .CancelError = True
        .ShowPrinter
        Me.txtPrtr = Printer.DeviceName
    End With
SP_END:
    Exit Sub
End Sub
Private Sub Form_Load()
    On Error Resume Next
    Me.txtPrtr = Printer.DeviceName
    Me.txtODBCTimeout = 90
    Me.spinODBC.Value = 90
    Me.dtpDate(0).Value = Format(Date, "dd mmm yyyy")
    Me.dtpDate(1).Value = Format(Date, "dd mmm yyyy")
    With Me.lstQType
        .clear
        .AddItem "Pickups from Packages"
        .AddItem "Contracts in Packages"
        .AddItem "Contracts in Reservations"
        .AddItem "Pickup Hotel Name and Date"
        .AddItem "KWA Triples"
        .AddItem "Documents Issued"
        .AddItem "Package in Tour Series"
        .AddItem "Package Price"
        .AddItem "Contract Price"
        .AddItem "Contract Cost"
        .AddItem "Tour Board Comparison"
        .AddItem "Summary Product Grouping"
        .AddItem "Contract Cost by Sage Code"
        .AddItem "Contract Cost by Tour Series"
        .ListIndex = 0
    End With
    LoadOfficeCombo
    LoadContractTypeCombo
End Sub
Private Sub LoadOfficeCombo()
    Dim x   As String
    x = "select office_id, office_name from dbo.office (nolock) order by office_name"
    LoadBox Me.cmbOffice, x, 0
End Sub
Private Sub LoadContractTypeCombo()
    Dim x   As String
    x = "select id, description from dbo.Lookup (nolock) where type = 'CONTRACT TYPE' and id > 0 order by description"
    LoadBox Me.cmbContractType, x, 0
End Sub
Private Sub RunQuery(Index As Integer)

    Dim txtSQL          As String
    Dim p               As Long
    Dim d               As Long
    Dim smp             As VB6MousePointer
    
    smp = GetMousePointer
    On Error GoTo RQ_ERR
    txtSQL = ""
    
    Select Case Index
        Case 0
            p = intNullToZero(Me.txtPckg)
            txtSQL = "SELECT " & _
                "pds.start_time, " & _
                "pds.start_date,pds.end_date," & _
                "service=case pds.room_type_id " & _
                "when 3 then 'Pickup' " & _
                "Else 'Dropoff' end, " & _
                "s.name as supplier_run, " & _
                "pds.comments as pickup_point, " & _
                "pds.service_address " & _
                "From " & _
                "dbo.package_detail_supplier (nolock) As pds " & _
                "INNER JOIN dbo.package_header (nolock) as p ON pds.package_id = p.package_id " & _
                "INNER JOIN dbo.supplier (nolock) as s ON pds.supplier_id = s.supplier_id " & _
                "Where pds.package_id=" & p & _
                " Order By pds.comments"
        Case 1
            p = intNullToZero(Me.txtContract)
            txtSQL = "select  p.package_id, " & _
                "h.pckg_description, h.status, p.room_type_id, " & _
                "p.pool_code, s.description, p.contract_id, " & _
                "c.description as ContractDescription " & _
                "from dbo.package_detail_supplier (nolock) as p " & _
                "inner join dbo.package_header_view (nolock) as h on p.package_id=h.package_id " & _
                "inner join dbo.contract (nolock) as c on p.contract_id=c.contract_id " & _
                "inner join dbo.vwLK_CONTRACT_TYPE (nolock) as s on c.supplier_code=s.id " & _
                "Where p.supplier_id <> 0 and p.contract_id=" & p
        Case 2
            p = intNullToZero(Me.txtContract)
            txtSQL = "select f.trip_id, " & _
                "f.contract_id, f.room_type_id, " & _
                "f.creation_date, f.detail_date, " & _
                "t.office_name, d.department " & _
                "from dbo.fit_trip_detail_supplier (nolock) as f " & _
                "inner join dbo.trip_header_view_short (nolock) as t on f.trip_id=t.trip_id " & _
                "inner join dbo.department (nolock) as d on t.department_id=d.department_id " & _
                "Where f.contract_id = " & p & " " & _
                "and f.detail_date >= '" & _
                    Format(Me.dtpDate(0), "dd mmm yyyy") & "'"
        Case 3
            d = intNullToZero(Me.txtDest)
            txtSQL = "select f.trip_id, " & _
                "f.comments3, f.detail_date, " & _
                "f.destination_id, v.Description " & _
                "from dbo.fit_trip_detail_supplier (nolock) as f " & _
                "inner join dbo.vwLK_MISC_CATEGORY (nolock) as v on f.room_type_id=v.id " & _
                "where f.detail_date >= '" & Format(Me.dtpDate(0), "dd mmm yyyy") & "' " & _
                "and f.destination_id=" & d & _
                " and f.room_type_id = 3" & _
                " and f.comments3 like '" & FixQuote(Me.txtContract) & "%'"
        Case 4
            txtSQL = "select f.trip_id, " & _
                "t.date_entered, f.detail_date, " & _
                "f.guest_config_id, r.guest_desc, " & _
                "f.contract_id, c.description as contract_desc " & _
                "from dbo.fit_trip_detail_supplier (nolock) as f " & _
                "inner join dbo.trip_header_view1 (nolock) as t on f.trip_id=t.trip_id " & _
                "inner join dbo.contract (nolock) as c on f.contract_id=c.contract_id " & _
                "inner join dbo.supplier_guest_config (nolock) as r on f.guest_config_id=r.guest_config_id " & _
                "where f.contract_id in (5846, 5847, 6569, 5715, 5679) " & _
                "and f.guest_config_id in (3,5,6) " & _
                "and f.detail_date >= getdate()"
        Case 5
            txtSQL = "select trip_id,doc_date," & _
                "office_name,department " & _
                "From dbo.trip_header_view1 (nolock) " & _
                "where doc_date between '" & _
                Format(Me.dtpDate(0).Value, "dd mmm yyyy") & _
                "' and '" & Format(Me.dtpDate(1).Value, "dd mmm yyyy") & "'"
            If Me.cmbOffice.ListIndex > -1 Then
                txtSQL = txtSQL & " and office_id = " & _
                Me.cmbOffice.ItemData(Me.cmbOffice.ListIndex)
            End If
            txtSQL = txtSQL & " order by doc_date,trip_id"
        ' KT 21/5/15 APP-915 - Add several queries to the Misc Query rpt tool user interface
        Case 6
            p = intNullToZero(Me.txtPckg)
            txtSQL = " exec usp_OdyAdmin_package_in_tour_series '" & Trim(p) & "'"
        Case 7
            txtSQL = " exec dbo.usp_package_price_bydate_rep  '" & Trim(Me.txtPackageList.Text) & "','" & Trim(Me.txtCurrList.Text) & "'"
        Case 8
            txtSQL = " exec dbo.usp_contract_price_rep  '" & Trim(Me.txtContractIDList.Text) & "'," & Me.cmbContractType.ItemData(Me.cmbContractType.ListIndex) & ", '" & Format(Me.dtpDate(0), "dd mmm yyyy") & "', '" & Format(Me.dtpDate(1), "dd mmm yyyy") & "'"
        Case 9
            txtSQL = " exec dbo.usp_contract_costs_by_booking_rep  '" & Format(Me.dtpDate(0), "dd mmm yyyy") & "', '" & Format(Me.dtpDate(1), "dd mmm yyyy") & "', '" & _
                     Trim(Me.txtBrandList.Text) & "', '" & Trim(Me.txtPackageTypeList.Text) & "', " & "'" & Trim(Me.txtTourMarketList.Text) & "', '" & _
                     Trim(Me.txtTourClassList.Text) & "', '" & Trim(Me.txtContractTypeList.Text) & "'"
        Case 10
            txtSQL = " exec dbo.usp_tourboard_comparision_rep  '" & Format(Me.dtpDate(0), "dd mmm yyyy") & "', '" & Format(Me.dtpDate(1), "dd mmm yyyy") & "', '" & _
                     Trim(Me.txtBrandList.Text) & "', '" & Trim(Me.txtPackageTypeList.Text) & "', " & "'" & Trim(Me.txtTourMarketList.Text) & "', '" & _
                     Trim(Me.txtTourClassList.Text) & "'"
        Case 11
            txtSQL = " exec usp_summary_product_grouping_rep '" & Trim(txtProductCat) & "'"
        ' KT 13/8/15 APP-2810 - Miscellaneous Query Report Contract Cost option to run by Sage Code
        Case 12
            txtSQL = " exec dbo.usp_contract_costs_by_sage_code '" & Format(Me.dtpDate(0), "dd mmm yyyy") & "', '" & Format(Me.dtpDate(1), "dd mmm yyyy") & "', '" & _
                     Trim(Me.txtSageCodeIDList.Text) & "'"
        ' APP-4206 - Contract Cost by Tour Series
        Case 13
            txtSQL = " exec dbo.usp_contract_costs_by_tour_series '" & Format(Me.dtpDate(0), "dd mmm yyyy") & "', '" & Format(Me.dtpDate(1), "dd mmm yyyy") & "', '" & _
                     Trim(Me.txtSageCodeIDList.Text) & "', '" & txtContract.Text & "', '" & txtBookingID & "', '" & txtTourSeries.Text & "', " & chkExcludeZeros.Value
    End Select
    If Len(txtSQL) > 0 Then
        Me.txtQTxt = txtSQL
        SetMousePointer vb6Hourglass
        Set rs = New ADODB.Recordset
        rs.Open txtSQL, gDB, adOpenStatic, adLockReadOnly
    End If
RQ_END:
    On Error Resume Next
    SetMousePointer smp
    Exit Sub
RQ_ERR:
    Ehandler Err.Number, Err.Description
    GoTo RQ_END
End Sub
Private Sub Form_Resize()
    On Error Resume Next
    With Me.grd1
        .width = Me.ScaleWidth - 100
        .height = Me.ScaleHeight - (.Top + 50)
        Me.Picture1.width = .width
        Me.Picture1.Top = .Top
        Me.Picture1.Left = .Left
        Me.Picture1.height = .height
    End With
End Sub
Private Sub lstQType_Click()

    Me.lblContract.Visible = False
    Me.txtContract.Visible = False
    Me.lblDest.Visible = False
    Me.txtDest.Visible = False
    Me.lblPckg.Visible = False
    Me.txtPckg.Visible = False
    Me.lblDate(0).Visible = False
    Me.lblDate(1).Visible = False
    Me.dtpDate(0).Visible = False
    Me.dtpDate(1).Visible = False
    Me.lblOffice.Visible = False
    Me.cmbOffice.Visible = False
    Me.lblPackageList.Visible = False
    Me.txtPackageList.Visible = False
    Me.lblCurrList.Visible = False
    Me.txtCurrList.Visible = False
    Me.txtContractIDList.Visible = False
    Me.lblContractIDList.Visible = False
    Me.cmbContractType.Visible = False
    Me.lblContractType.Visible = False
    Me.lblStartDate.Visible = False
    Me.lblEndDate.Visible = False
    Me.txtBrandList.Visible = False
    Me.lblBrandList.Visible = False
    Me.txtPackageTypeList.Visible = False
    Me.lblPackageTypeList.Visible = False
    Me.txtTourMarketList.Visible = False
    Me.lblTourMarketList.Visible = False
    Me.txtTourClassList.Visible = False
    Me.lblTourClassList.Visible = False
    Me.txtContractTypeList.Visible = False
    Me.lblContractTypeList.Visible = False
    Me.txtProductCat.Visible = False
    Me.lblProductCat.Visible = False
    Me.txtSageCodeIDList.Visible = False
    Me.lblSageCodeIDList.Visible = False
    Me.txtBookingID.Visible = False
    Me.lblBooking.Visible = False
    Me.txtTourSeries.Visible = False
    Me.lblTourSeries.Visible = False
    Me.chkExcludeZeros.Visible = False
    Me.chkExcludeZeros.Value = False
    
    Select Case Me.lstQType.ListIndex
        Case 0, 6
            Me.txtPckg.Top = 360
            Me.lblPckg.Top = 360
            Me.txtPckg.Visible = True
            Me.lblPckg.Visible = True
        Case 1
            Me.lblContract.Top = 360
            Me.txtContract.Top = 360
            Me.lblContract.Visible = True
            Me.txtContract.Visible = True
        Case 2
            Me.lblContract.Top = 360
            Me.txtContract.Top = 360
            Me.dtpDate(0).Top = 720
            Me.lblDate(0).Top = 720
            Me.txtContract.Visible = True
            Me.lblContract.Visible = True
            Me.dtpDate(0).Visible = True
            Me.lblDate(0).Visible = True
            Me.lblContract.Caption = "Contract"
            Me.lblDate(0).Caption = "Detail Date"
        Case 3
            Me.lblContract.Top = 360
            Me.txtContract.Top = 360
            Me.txtDest.Top = 720
            Me.lblDest.Top = 720
            Me.dtpDate(0).Top = 1080
            Me.lblDate(0).Top = 1080
            Me.txtContract.Visible = True
            Me.lblContract.Visible = True
            Me.lblContract.Caption = "Hotel"
            Me.txtDest.Visible = True
            Me.lblDest.Visible = True
            Me.dtpDate(0).Visible = True
            Me.lblDate(0).Visible = True
            Me.lblDate(0).Caption = "Detail Date"
        Case 5
            Me.dtpDate(0).Top = 360
            Me.lblDate(0).Top = 360
            Me.dtpDate(1).Top = 720
            Me.lblDate(1).Top = 720
            Me.lblOffice.Top = 1080
            Me.cmbOffice.Top = 1400
            Me.dtpDate(0).Visible = True
            Me.lblDate(0).Visible = True
            Me.lblDate(0).Caption = "Start Date"
            Me.dtpDate(1).Visible = True
            Me.lblDate(1).Visible = True
            Me.lblDate(1).Caption = "End Date"
            Me.lblOffice.Visible = True
            Me.cmbOffice.Visible = True
        Case 7
            Me.txtPackageList.Top = 360
            Me.lblPackageList.Top = 360
            Me.txtPackageList.Visible = True
            Me.lblPackageList.Visible = True
            Me.txtCurrList.Top = 2500
            Me.lblCurrList.Top = 2500
            Me.txtCurrList.Visible = True
            Me.lblCurrList.Visible = True
        Case 8
            Me.txtContractIDList.Top = 360
            Me.lblContractIDList.Top = 360
            Me.txtContractIDList.Visible = True
            Me.lblContractIDList.Visible = True
            Me.lblContractType.Top = 2500
            Me.cmbContractType.Top = 2500
            Me.lblContractType.Visible = True
            Me.cmbContractType.Visible = True
            Me.lblStartDate.Visible = True
            Me.lblStartDate.Top = 3000
            Me.dtpDate(0).Top = 3000
            Me.lblDate(0).Top = 3000
            Me.dtpDate(0).Visible = True
            Me.lblEndDate.Visible = True
            Me.lblEndDate.Top = 3480
            Me.dtpDate(1).Top = 3480
            Me.lblDate(1).Top = 3480
            Me.dtpDate(1).Visible = True
        Case 9
            Me.lblStartDate.Visible = True
            Me.lblStartDate.Top = 360
            Me.dtpDate(0).Top = 360
            Me.lblDate(0).Top = 360
            Me.dtpDate(0).Visible = True
            Me.lblEndDate.Visible = True
            Me.lblEndDate.Top = 720
            Me.dtpDate(1).Top = 720
            Me.lblDate(1).Top = 720
            Me.dtpDate(1).Visible = True
            Me.txtBrandList.Top = 1080
            Me.lblBrandList.Top = 1080
            Me.txtBrandList.Visible = True
            Me.lblBrandList.Visible = True
            Me.txtPackageTypeList.Top = 1760
            Me.lblPackageTypeList.Top = 1760
            Me.txtPackageTypeList.Visible = True
            Me.lblPackageTypeList.Visible = True
            Me.txtTourMarketList.Top = 2480
            Me.lblTourMarketList.Top = 2480
            Me.txtTourMarketList.Visible = True
            Me.lblTourMarketList.Visible = True
            Me.txtTourClassList.Top = 3200
            Me.lblTourClassList.Top = 3200
            Me.txtTourClassList.Visible = True
            Me.lblTourClassList.Visible = True
            Me.txtContractTypeList.Top = 3920
            Me.lblContractTypeList.Top = 3920
            Me.txtContractTypeList.Visible = True
            Me.lblContractTypeList.Visible = True
        Case 10
            Me.lblStartDate.Visible = True
            Me.lblStartDate.Top = 360
            Me.dtpDate(0).Top = 360
            Me.lblDate(0).Top = 360
            Me.dtpDate(0).Visible = True
            Me.lblEndDate.Visible = True
            Me.lblEndDate.Top = 720
            Me.dtpDate(1).Top = 720
            Me.lblDate(1).Top = 720
            Me.dtpDate(1).Visible = True
            Me.txtBrandList.Top = 1080
            Me.lblBrandList.Top = 1080
            Me.txtBrandList.Visible = True
            Me.lblBrandList.Visible = True
            Me.txtPackageTypeList.Top = 1760
            Me.lblPackageTypeList.Top = 1760
            Me.txtPackageTypeList.Visible = True
            Me.lblPackageTypeList.Visible = True
            Me.txtTourMarketList.Top = 2480
            Me.lblTourMarketList.Top = 2480
            Me.txtTourMarketList.Visible = True
            Me.lblTourMarketList.Visible = True
            Me.txtTourClassList.Top = 3200
            Me.lblTourClassList.Top = 3200
            Me.txtTourClassList.Visible = True
            Me.lblTourClassList.Visible = True
        Case 11
            Me.txtProductCat.Top = 360
            Me.lblProductCat.Top = 360
            Me.txtProductCat.Visible = True
            Me.lblProductCat.Visible = True
        Case 12
            Me.lblStartDate.Visible = True
            Me.lblStartDate.Top = 360
            Me.dtpDate(0).Top = 360
            Me.lblDate(0).Top = 360
            Me.dtpDate(0).Visible = True
            Me.lblEndDate.Visible = True
            Me.lblEndDate.Top = 720
            Me.dtpDate(1).Top = 720
            Me.lblDate(1).Top = 720
            Me.dtpDate(1).Visible = True
            Me.txtSageCodeIDList.Visible = True
            Me.lblSageCodeIDList.Visible = True
        Case 13
            ' APP-4206 - Contract Cost by Tour Series
            Me.lblStartDate.Visible = True
            Me.lblStartDate.Top = 360
            Me.dtpDate(0).Top = 360
            Me.lblDate(0).Top = 360
            Me.dtpDate(0).Visible = True
            Me.lblEndDate.Visible = True
            Me.lblEndDate.Top = 720
            Me.dtpDate(1).Top = 720
            Me.lblDate(1).Top = 720
            Me.lblContract.Top = 1080
            Me.txtContract.Top = 1080
            Me.lblContract.Visible = True
            Me.txtContract.Visible = True
            Me.dtpDate(1).Visible = True
            Me.txtSageCodeIDList.Visible = True
            Me.lblSageCodeIDList.Visible = True
            Me.txtBookingID.Top = 1440
            Me.lblBooking.Top = 1440
            Me.txtBookingID.Visible = True
            Me.lblBooking.Visible = True
            Me.txtTourSeries.Top = 1800
            Me.lblTourSeries.Top = 1800
            Me.txtTourSeries.Visible = True
            Me.lblTourSeries.Visible = True
            Me.chkExcludeZeros.Visible = True
            Me.chkExcludeZeros.Top = 2160
            
    End Select
End Sub
Private Sub spinODBC_Change()
    Me.txtODBCTimeout = Me.spinODBC.Value
    gDB.CommandTimeout = CLng(Me.txtODBCTimeout)
End Sub
