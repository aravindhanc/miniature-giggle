VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmTest 
   Caption         =   "Form1"
   ClientHeight    =   4665
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9135
   LinkTopic       =   "Form1"
   ScaleHeight     =   4665
   ScaleWidth      =   9135
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   1815
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   8295
      Begin VB.TextBox txtDest 
         Height          =   285
         Left            =   4560
         TabIndex        =   14
         Top             =   960
         Width           =   1455
      End
      Begin VB.ListBox lstQType 
         Height          =   1230
         Left            =   120
         TabIndex        =   12
         Top             =   480
         Width           =   2415
      End
      Begin VB.CommandButton cmdPGrid 
         Caption         =   "Grid"
         Height          =   375
         Index           =   2
         Left            =   6720
         TabIndex        =   10
         Top             =   1200
         Width           =   1455
      End
      Begin VB.TextBox txtContract 
         Height          =   285
         Left            =   4560
         TabIndex        =   9
         Top             =   600
         Width           =   1455
      End
      Begin VB.TextBox txtPckg 
         Height          =   285
         Left            =   4560
         TabIndex        =   8
         Top             =   240
         Width           =   1455
      End
      Begin VB.CommandButton cmdPGrid 
         Caption         =   "Print"
         Height          =   375
         Index           =   0
         Left            =   6720
         TabIndex        =   3
         Top             =   720
         Width           =   1455
      End
      Begin VB.CommandButton cmdPGrid 
         Caption         =   "Preview"
         Height          =   375
         Index           =   1
         Left            =   6720
         TabIndex        =   2
         Top             =   240
         Width           =   1455
      End
      Begin MSComCtl2.DTPicker dtpDate 
         Height          =   315
         Left            =   4560
         TabIndex        =   6
         Top             =   1320
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         Format          =   22609921
         CurrentDate     =   38126
      End
      Begin VB.Label lblDest 
         Caption         =   "Destination"
         Height          =   255
         Left            =   3000
         TabIndex        =   15
         Top             =   960
         Width           =   1335
      End
      Begin VB.Label Label1 
         Caption         =   "Report"
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   13
         Top             =   240
         Width           =   1575
      End
      Begin VB.Label lblDate 
         Caption         =   "Date"
         Height          =   255
         Left            =   3000
         TabIndex        =   7
         Top             =   1320
         Width           =   1335
      End
      Begin VB.Label lblContract 
         Caption         =   "Contract"
         Height          =   255
         Left            =   3000
         TabIndex        =   5
         Top             =   600
         Width           =   1335
      End
      Begin VB.Label lblPckg 
         Caption         =   "Package"
         Height          =   255
         Left            =   3000
         TabIndex        =   4
         Top             =   240
         Width           =   1335
      End
   End
   Begin MSDataGridLib.DataGrid grd1 
      Height          =   1815
      Left            =   0
      TabIndex        =   11
      Top             =   1920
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
   Begin VB.PictureBox Picture1 
      BackColor       =   &H00FFFFFF&
      Height          =   2175
      Left            =   3480
      ScaleHeight     =   2115
      ScaleWidth      =   1935
      TabIndex        =   0
      Top             =   1920
      Width           =   1995
   End
End
Attribute VB_Name = "frmTest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rs          As ADODB.Recordset
Dim cpr         As New clsPrintRecordset


Private Sub cmdPGrid_Click(Index As Integer)

    Dim p As Long
    
    Me.Picture1.Visible = False
    Me.grd1.Visible = False
    RunQuery Me.lstQType.ListIndex
    
    Select Case Index
        Case 0
            With cpr
                .Copies = 1
                .Zoom = 90
                .MaxRecords = 4000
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
    End Select
End Sub
Private Sub Form_Load()
    With Me.lstQType
        .clear
        .AddItem "Pickups from Packages"
        .AddItem "Contracts in Packages"
        .AddItem "Contracts in Reservations"
        .AddItem "Pickup Hotel Name and Date"
        .AddItem "KWA Triples"
        .ListIndex = 0
    End With
End Sub
Private Sub RunQuery(Index As Integer)

    Dim txtSQL          As String
    Dim p               As Long
    Dim d               As Long
    Dim smp             As VB6MousePointer
    
    smp = GetMousePointer
    On Error GoTo RQ_ERR
    
    Select Case Index
        Case 0
            p = intNullToZero(Me.txtPckg)
            txtSQL = "SELECT " & _
                "pds.start_time, " & _
                "service=case pds.room_type_id " & _
                "when 3 then 'Pickup' " & _
                "Else 'Dropoff' end, " & _
                "s.name as supplier_run, " & _
                "pds.comments as pickup_point, " & _
                "pds.service_address " & _
                "From " & _
                "package_detail_supplier As pds " & _
                "INNER JOIN package_header as p ON pds.package_id = p.package_id " & _
                "INNER JOIN supplier as s ON pds.supplier_id = s.supplier_id " & _
                "Where pds.package_id=" & p & _
                " Order By pds.comments"
            SetMousePointer vb6Hourglass
            Set rs = New ADODB.Recordset
            rs.Open txtSQL, gDB, adOpenStatic, adLockReadOnly
        Case 1
            p = intNullToZero(Me.txtContract)
            txtSQL = "select  p.package_id, " & _
                "h.pckg_description, p.room_type_id, " & _
                "p.pool_code, s.description, p.contract_id, " & _
                "c.description as ContractDescription " & _
                "from package_detail_supplier as p " & _
                "inner join package_header as h on p.package_id=h.package_id " & _
                "inner join contract as c on p.contract_id=c.contract_id " & _
                "inner join vwLK_CONTRACT_TYPE as s on c.supplier_code=s.id " & _
                "Where p.supplier_id <> 0 and p.contract_id=" & p
            SetMousePointer vb6Hourglass
            Set rs = New ADODB.Recordset
            rs.Open txtSQL, gDB, adOpenStatic, adLockReadOnly
        Case 2
            p = intNullToZero(Me.txtContract)
            txtSQL = "select f.trip_id, " & _
                "f.contract_id, f.room_type_id, " & _
                "f.creation_date, f.detail_date, " & _
                "t.office_name, t.department " & _
                "from fit_trip_detail_supplier as f " & _
                "inner join trip_header_view as t on f.trip_id=t.trip_id " & _
                "Where f.contract_id = " & p & " " & _
                "and f.creation_date >= '" & _
                    Format(Me.dtpDate, "dd mmm yyyy") & "'"
            SetMousePointer vb6Hourglass
            Set rs = New ADODB.Recordset
            rs.Open txtSQL, gDB, adOpenStatic, adLockReadOnly
        Case 3
            d = intNullToZero(Me.txtDest)
            txtSQL = "select f.trip_id, " & _
                "f.comments3, f.detail_date, " & _
                "f.destination_id, v.Description " & _
                "from fit_trip_detail_supplier as f " & _
                "inner join vwLK_MISC_CATEGORY as v on f.room_type_id=v.id " & _
                "where f.detail_date >= '" & Format(Me.dtpDate, "dd mmm yyyy") & "' " & _
                "and f.destination_id=" & d & _
                " and f.room_type_id = 3"
            SetMousePointer vb6Hourglass
            Set rs = New ADODB.Recordset
            rs.Open txtSQL, gDB, adOpenStatic, adLockReadOnly
        Case 4
            txtSQL = "select f.trip_id, " & _
                "t.date_entered, f.detail_date, " & _
                "f.guest_config_id, r.guest_desc, " & _
                "f.contract_id, c.description as contract_desc " & _
                "from fit_trip_detail_supplier as f " & _
                "inner join trip_header_view as t on f.trip_id=t.trip_id " & _
                "inner join contract as c on f.contract_id=c.contract_id " & _
                "inner join supplier_guest_config as r on f.guest_config_id=r.guest_config_id " & _
                "where f.contract_id in (5846, 5847, 6569, 5715, 5679) " & _
                "and f.guest_config_id in (3,5,6) " & _
                "and f.detail_date >= getdate()"
            SetMousePointer vb6Hourglass
            Set rs = New ADODB.Recordset
            rs.Open txtSQL, gDB, adOpenStatic, adLockReadOnly
    End Select
    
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
        .width = Me.ScaleWidth
        .height = Me.ScaleHeight - (.Top + 50)
        Me.Picture1.width = .width
        Me.Picture1.Top = .Top
        Me.Picture1.Left = .Left
        Me.Picture1.height = .height
    End With
End Sub
Private Sub lstQType_Click()

    Me.lblContract.enabled = False
    Me.lblContract.enabled = False
    Me.lblDest.enabled = False
    Me.lblPckg.enabled = False
    Select Case Me.lstQType.ListIndex
        Case 0
            Me.txtPckg.enabled = True
            Me.lblPckg.enabled = True
        Case 1
            Me.txtContract.enabled = True
            Me.lblContract.enabled = True
        Case 2
            Me.txtContract.enabled = True
            Me.dtpDate.enabled = True
            Me.lblContract.enabled = True
            Me.lblDate.enabled = True
        Case 3
            Me.txtDest.enabled = True
            Me.dtpDate.enabled = True
            Me.lblDest.enabled = True
            Me.lblDate.enabled = True
    End Select
End Sub
