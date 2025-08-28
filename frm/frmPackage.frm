VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form frmPackage 
   Caption         =   "Packages"
   ClientHeight    =   8370
   ClientLeft      =   135
   ClientTop       =   -1515
   ClientWidth     =   11520
   ClipControls    =   0   'False
   ForeColor       =   &H80000008&
   Icon            =   "frmPackage.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   8370
   ScaleWidth      =   11520
   StartUpPosition =   2  'CenterScreen
   Tag             =   "Company"
   Begin VB.TextBox txtDetail 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      Height          =   285
      Left            =   3840
      MultiLine       =   -1  'True
      TabIndex        =   18
      Top             =   4920
      Width           =   3975
   End
   Begin VB.CommandButton cmdDynamicPricing 
      Caption         =   "Pricing Maintenance"
      Enabled         =   0   'False
      Height          =   375
      Left            =   8040
      TabIndex        =   20
      Top             =   2520
      Width           =   1695
   End
   Begin VB.Frame fmeDays 
      Caption         =   "Departure Day:"
      Height          =   1180
      Left            =   20
      TabIndex        =   19
      Top             =   2520
      Width           =   3135
      Begin VB.OptionButton opt 
         Alignment       =   1  'Right Justify
         Caption         =   "Sat"
         Height          =   200
         Index           =   7
         Left            =   2380
         TabIndex        =   9
         Top             =   750
         Width           =   585
      End
      Begin VB.OptionButton opt 
         Alignment       =   1  'Right Justify
         Caption         =   "Fri"
         Height          =   200
         Index           =   6
         Left            =   1720
         TabIndex        =   8
         Top             =   750
         Width           =   495
      End
      Begin VB.OptionButton opt 
         Alignment       =   1  'Right Justify
         Caption         =   "Thu"
         Height          =   200
         Index           =   5
         Left            =   890
         TabIndex        =   7
         Top             =   750
         Width           =   585
      End
      Begin VB.OptionButton opt 
         Alignment       =   1  'Right Justify
         Caption         =   "Wed"
         Height          =   200
         Index           =   4
         Left            =   70
         TabIndex        =   6
         Top             =   750
         Width           =   675
      End
      Begin VB.OptionButton opt 
         Alignment       =   1  'Right Justify
         Caption         =   "Tue"
         Height          =   200
         Index           =   3
         Left            =   2350
         TabIndex        =   5
         Top             =   270
         Width           =   615
      End
      Begin VB.OptionButton opt 
         Alignment       =   1  'Right Justify
         Caption         =   "Mon"
         Height          =   200
         Index           =   2
         Left            =   1600
         TabIndex        =   4
         Top             =   270
         Width           =   615
      End
      Begin VB.OptionButton opt 
         Alignment       =   1  'Right Justify
         Caption         =   "Sun"
         Height          =   200
         Index           =   1
         Left            =   860
         TabIndex        =   3
         Top             =   270
         Width           =   615
      End
      Begin VB.OptionButton opt 
         Alignment       =   1  'Right Justify
         Caption         =   "All"
         Height          =   200
         Index           =   0
         Left            =   150
         TabIndex        =   2
         Top             =   270
         Value           =   -1  'True
         Width           =   495
      End
   End
   Begin MSComctlLib.TreeView trvPrice 
      Height          =   1875
      Left            =   15
      TabIndex        =   17
      Top             =   6405
      Width           =   3135
      _ExtentX        =   5530
      _ExtentY        =   3307
      _Version        =   393217
      Indentation     =   88
      Appearance      =   1
   End
   Begin VB.ListBox lstDep 
      ForeColor       =   &H00C00000&
      Height          =   1815
      Left            =   20
      TabIndex        =   14
      Top             =   3990
      Width           =   3135
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Save Layout"
      Height          =   375
      Index           =   1
      Left            =   9960
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   2520
      Width           =   1455
   End
   Begin MSFlexGridLib.MSFlexGrid grdPckg 
      Height          =   2175
      Left            =   120
      TabIndex        =   1
      Top             =   240
      Width           =   11295
      _ExtentX        =   19923
      _ExtentY        =   3836
      _Version        =   393216
      SelectionMode   =   1
      AllowUserResizing=   3
   End
   Begin MSComctlLib.TreeView trvDetail 
      Height          =   5235
      Left            =   3240
      TabIndex        =   12
      Top             =   3000
      Width           =   8175
      _ExtentX        =   14420
      _ExtentY        =   9234
      _Version        =   393217
      Indentation     =   706
      Style           =   7
      FullRowSelect   =   -1  'True
      ImageList       =   "imglst"
      Appearance      =   1
   End
   Begin MSComctlLib.ImageList imglst 
      Left            =   5160
      Top             =   2400
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   2
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPackage.frx":0442
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPackage.frx":0994
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Do NOT Save Layout"
      Height          =   375
      Index           =   2
      Left            =   6120
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   2520
      Width           =   1695
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Select a Package:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   1575
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Package Prices:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   3
      Left            =   120
      TabIndex        =   15
      Top             =   6100
      Width           =   1335
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Departure Dates:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   13
      Top             =   3730
      Width           =   1335
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Package Layout"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   3240
      TabIndex        =   16
      Top             =   2700
      Width           =   1455
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Open"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Find ..."
         Index           =   2
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Export"
         Index           =   4
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   5
      End
      Begin VB.Menu flemnu 
         Caption         =   "&TourPlan"
         Index           =   6
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   7
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   8
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   2
      Begin VB.Menu optmnu 
         Caption         =   "&Add ..."
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Delete"
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Modify ..."
         Index           =   2
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu optmnu 
         Caption         =   "De&parture Dates ..."
         Index           =   4
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   5
      End
      Begin VB.Menu optmnu 
         Caption         =   "Build Pax Itineraries ..."
         Index           =   6
      End
      Begin VB.Menu optmnu 
         Caption         =   "Manage Pax &Itineraries ..."
         Index           =   7
      End
      Begin VB.Menu optmnu 
         Caption         =   "Manage &Change of Itinerary"
         Index           =   8
      End
      Begin VB.Menu optmnu 
         Caption         =   "Manage General Ledger codes"
         Index           =   9
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Notations ..."
         Index           =   10
      End
      Begin VB.Menu optmnu 
         Caption         =   "Me&ssages..."
         Enabled         =   0   'False
         Index           =   11
         Begin VB.Menu msgmnu 
            Caption         =   "&Booking Letters"
            Index           =   0
         End
         Begin VB.Menu msgmnu 
            Caption         =   "&Rebooking Letters"
            Index           =   1
         End
         Begin VB.Menu msgmnu 
            Caption         =   "&Confirmation Letters"
            Index           =   2
         End
         Begin VB.Menu msgmnu 
            Caption         =   "&View Correspondence..."
            Index           =   3
         End
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   12
      End
      Begin VB.Menu optmnu 
         Caption         =   "Cancellation/Deposit/Final Payment &Rules..."
         Index           =   13
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Layout"
      Index           =   3
      Begin VB.Menu daymnu 
         Caption         =   "&Add Layout Item ..."
         Index           =   0
      End
      Begin VB.Menu daymnu 
         Caption         =   "&Delete Layout Item(s)"
         Index           =   1
      End
      Begin VB.Menu daymnu 
         Caption         =   "&Modify Layout Item ..."
         Index           =   2
      End
      Begin VB.Menu daymnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu daymnu 
         Caption         =   "&Save Layout && Itinerary"
         Index           =   4
      End
      Begin VB.Menu daymnu 
         Caption         =   "&Do NOT Save Layout && Itinerary"
         Index           =   5
      End
      Begin VB.Menu daymnu 
         Caption         =   "-"
         Index           =   6
      End
      Begin VB.Menu daymnu 
         Caption         =   "Import &Layout Items ..."
         Index           =   7
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Pricing"
      Index           =   4
      Begin VB.Menu prcmnu 
         Caption         =   "&Package Prices By Departure Date ..."
         Index           =   0
      End
      Begin VB.Menu prcmnu 
         Caption         =   "Packages Prices by &Item ..."
         Index           =   1
      End
      Begin VB.Menu prcmnu 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu prcmnu 
         Caption         =   "POTF"
         Index           =   3
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Sort"
      Index           =   5
      Begin VB.Menu srtmnu 
         Caption         =   "By Creation &Date"
         Index           =   0
      End
      Begin VB.Menu srtmnu 
         Caption         =   "By &Creator"
         Index           =   1
      End
      Begin VB.Menu srtmnu 
         Caption         =   "By &Package Id"
         Index           =   2
      End
      Begin VB.Menu srtmnu 
         Caption         =   "By Package &Name"
         Checked         =   -1  'True
         Index           =   3
      End
      Begin VB.Menu srtmnu 
         Caption         =   "By &Status"
         Index           =   4
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Report"
      Index           =   6
      Begin VB.Menu rptmnu 
         Caption         =   "&Package Status Report ..."
         Index           =   0
      End
      Begin VB.Menu rptmnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu rptmnu 
         Caption         =   "Package &Activity Report ..."
         Index           =   2
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Package Brand Definitions"
         Index           =   3
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Contracts Missing Costs"
         Index           =   4
      End
      Begin VB.Menu rptmnu 
         Caption         =   "-"
         Index           =   5
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Reload Summary Grouping Table"
         Enabled         =   0   'False
         Index           =   6
         Visible         =   0   'False
      End
      Begin VB.Menu rptmnu 
         Caption         =   "Package Summary and Pricing Info"
         Index           =   7
      End
      Begin VB.Menu rptmnu 
         Caption         =   "CMS Pricing Info"
         Index           =   8
      End
   End
End
Attribute VB_Name = "frmPackage"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' ****************************************************************
' dc-mod #1568  2013-05-27  Add optional text, city
' dc-mod #1568  2013-05-27  Change the time format "hh:mm:ss"
' dc-mod #1616  2013-07-05  Change endtime year to 2050
' kt-mod APP-392 2014-09-17 Packages - Show Grp no. in colour and do not allow duplications on saving
' kt-mod APP-3011 2015-08-12 Package View, add new column for Web API and Sage Code
' kt-mod APP-3119 2015-09-7 Copying a package without a sage code, not saving new package
' KT-mod BI-265   2017-09-04 Add Pax Days column to Package View area
' KT-mod DP-48  2018-04-10  Flag on Package and Contract Admin Screens if a Dynamic Price Added
' KT-mod APP-6237 2018-05-10 When viewing the yellow note in packages, the Dynamic Price field is covering up information.
' dc-mod DP-99  2018-10-09  As a Pricing Analyst, I'd like to OPEN the pricing maintenance screen from packages screen, so that I can view pricing data related to the selected package
' ****************************************************************


Option Explicit

Const title         As String = "Package"

Dim saveFindTxt     As String
Dim tourStatus      As Integer   'kc TP 9/10/2001
'0 - Variation
'1 - Precursor
'2 - Not Tour related
Dim TourID          As Long

Dim prvRead         As Boolean
Dim prvModify       As Boolean
Dim prvDelete       As Boolean
Dim ctrlState       As Boolean 'ph 23.06.2005
Dim leftButtonState As Boolean 'ph 23.06.2005
Dim arrLineColour()              As Long

Private Type pckgType
'Temporary work area definition for Packages
    counter As Integer
    package_id As Long
    contract_id As Long
    supplier_id As Long
    supplier_name As String
    supplier_type As Integer
    room_type_id As Integer
    code1 As Integer
    start_day As Integer
    start_date As String
    end_date As String
    start_time As String
    no_days As Integer
    est_cost As Currency
    item_type As String
    invoice As Integer
    voucher As Integer
    pool_code As String
    comments As String
    comments2 As String
    non_comm As Single
    consolidate As Integer
    div_pax As Integer
    air_type As String
    Class As String
    flight As String
    extend As Integer
    link As Single
    link_group As Integer
    link_text As String
    gst_tax As Currency
    currency_code As String
    dow As String
    item_desc As String
    city_id As Integer
    office_id As Integer        'kc mod 142
    department_id As Integer    'kc mod 142
    UTC_offset As Integer       'kc UTC 11/10/2001
    price_build As Integer     'kc Pricing 15/10/2001
    itin_ID As String
    address As String
    use_pckg_comm As Integer
    layout_desc As String
    city_name As String
    start_daya As Integer
End Type

'define package array work area

Private item_id() As pckgType
Private sub_id() As pckgType    'define subpackage array work area
Private orig_item_id() As pckgType   'define package array work area

Private Type guestType
'temporary work area definition for?
    guest_config_id As Integer
    no_room As Integer
    no_adult As Integer
    no_child As Integer
End Type
Private guest As guestType      'define guest configuration array work area

' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lparam As Any) As Long



Private Sub LoadDepartures()
Dim txtSQL As String
Dim rcds&
'kc MOD TP 23/7/01
'This subroutine has been taken from grdpckg_click as
'is now referenced by grdpckg_click and daymnu_click
'This subroutine populates the lstdep box with
'departure dates from package_price record.
    
    lstDep.clear
    If Trim(grdPckg.TextMatrix(grdPckg.row, 9)) <> 1 Then
        txtSQL$ = "SELECT DISTINCT package_id, start_date, end_date, case when start_date = end_date then '(' + datename(dw, start_date) + ')' else '(' + days_of_week + ')' end " & _
            "FROM package_price WHERE package_id = " & _
            grdPckg.RowData(grdPckg.row) & _
            " AND price_config_id > 0" & _
            " ORDER BY start_date, end_date"
        rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
        If rcds& > 0 Then  'if data retrieved, load data
            Do Until RECSET(0).EOF
                If RECSET(0)("start_date") = RECSET(0)("end_date") Then
                    lbl(2).Tag = 1
                Else
                    lbl(2).Tag = 2
                    Exit Do
                End If
                RECSET(0).MoveNext
            Loop
            RECSET(0).MoveFirst
            lstDep.AddItem "Show All Items"
            Do Until RECSET(0).EOF
                If lbl(2).Tag = 1 Then
                    lstDep.AddItem Format(RECSET(0).fields(1).Value, gDateFmt) & "     " & RECSET(0).fields(3).Value
                Else
                    lstDep.AddItem Format(RECSET(0).fields(1).Value, gDateFmt) & " - " & Format(RECSET(0).fields(2).Value, gDateFmt) & "     " & RECSET(0).fields(3).Value
                End If
                lstDep.ItemData(lstDep.NewIndex) = RECSET(0).fields(0).Value
                RECSET(0).MoveNext
            Loop
        Else
            txtSQL$ = "SELECT DISTINCT package_id, start_date, end_date, case when start_date = end_date then '(' + datename(dw, start_date) + ')' else '(' + days_of_week + ')' end " & _
                "FROM package_price WHERE package_id = " & _
                grdPckg.RowData(grdPckg.row) & _
                " AND price_config_id = 0" & _
                " ORDER BY start_date, end_date"
            rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
            If rcds& > 0 Then  'if data retrieved, load data
                Do Until RECSET(0).EOF
                    If RECSET(0)("start_date") = RECSET(0)("end_date") Then
                        lbl(2).Tag = 1
                    Else
                        lbl(2).Tag = 2
                        Exit Do
                    End If
                    RECSET(0).MoveNext
                Loop
                RECSET(0).MoveFirst
                lstDep.AddItem "Show All Items"
                Do Until RECSET(0).EOF
                    If lbl(2).Tag = 1 Then
                        lstDep.AddItem Format(RECSET(0).fields(1).Value, gDateFmt) & "     " & RECSET(0).fields(3).Value
                    Else
                        lstDep.AddItem Format(RECSET(0).fields(1).Value, gDateFmt) & " - " & Format(RECSET(0).fields(2).Value, gDateFmt) & "     " & RECSET(0).fields(3).Value
                    End If
                    lstDep.ItemData(lstDep.NewIndex) = RECSET(0).fields(0).Value
                    RECSET(0).MoveNext
                Loop
            End If
        End If
        If lstDep.ListCount > 0 Then
            Dim Temp
            Const LB_SETCURSEL = &H186
            Temp = SendMessage(lstDep.hwnd, LB_SETCURSEL, 0, 0&) 'ph 27.09.2005 This selects the first list item without calling the click method.
        End If
        mnu(4).enabled = prvModify
        optmnu(4).enabled = prvModify
        lbl(3).Caption = "Package Prices"
    Else
        mnu(4).enabled = False
        optmnu(4).enabled = False
        lbl(3).Caption = "Main Packages"
        txtSQL$ = "SELECT DISTINCT package_header_view.package_id, CONVERT(varchar(5), package_header_view.package_id) + ' ' + package_header_view.pckg_description + ' (' + package_header_view.status + ')'  AS pckg_name From package_header_view, package_detail_supplier Where package_header_view.package_id = package_detail_supplier.package_id And package_detail_supplier.supplier_type = 0 And package_detail_supplier.contract_id = " & grdPckg.RowData(grdPckg.row) & " ORDER BY package_header_view.package_id desc"
        'MsgBox txtSQL$
        rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
        If rcds& > 0 Then
            Do Until RECSET(0).EOF
                trvPrice.Nodes.Add , , , RECSET(0)("pckg_name")
                RECSET(0).MoveNext
            Loop
        End If
    End If
End Sub

Private Sub LoadLayout()
'This subroutine will build the Package Layouts (trvDetail)

Dim txtSQL$
Dim rcds&
Dim i As Integer
Dim j As Integer
Dim k As Integer
Dim l As Integer
Dim flag As Integer
Dim itemNode As Node
Dim foundNode As Boolean
Dim stDate As String
Dim EDate As String 'start and end dates for a given departure
Dim currDay As Integer
Dim nodeIndex(99)  'ph 27.09.2005 Mod1865
Dim link_info As String
Dim tmpStDate As String
Dim tmpEDate As String
Dim lColor  As Long


    currDay = 1
    
    On Error GoTo LL_ERR
    
    'initialise the tree
    trvDetail.Nodes.clear
     
    If Val(grdPckg.TextMatrix(grdPckg.row, 5)) <= 0 Then Exit Sub   '#Days
        
    If Trim$(grdPckg.TextMatrix(grdPckg.row, 9)) <> 1 Then   'If pckg type not subpackage
        Set itemNode = trvDetail.Nodes.Add(, tvwNext, "Day0", "Pre Accommodations", 1)  'set up preaccommodation node as 1st node
        ReDim Preserve arrLineColour(trvDetail.Nodes.count)
        itemNode.Expanded = True
        nodeIndex(0) = trvDetail.Nodes.count    'ph Create array of days -> node indexes to increase speed.
    End If
        
    For i = 1 To Val(grdPckg.TextMatrix(grdPckg.row, 5))    'for all days in package
        Set itemNode = trvDetail.Nodes.Add(, tvwNext, "Day" & i, "Day " & i, 1)
        ReDim Preserve arrLineColour(trvDetail.Nodes.count)
        itemNode.Expanded = True
        nodeIndex(i) = trvDetail.Nodes.count
    Next i
    
    If Trim(grdPckg.TextMatrix(grdPckg.row, 9)) <> 1 Then   'if pckg type not subpackage
        Set itemNode = trvDetail.Nodes.Add(, tvwNext, "Day99", "Post Accommodations", 1)  'set up post accommodation node as last node
        ReDim Preserve arrLineColour(trvDetail.Nodes.count)
        itemNode.Expanded = True
        nodeIndex(99) = trvDetail.Nodes.count
    End If
    
'exit if no layout items exist
    If UBound(item_id) <= 0 Then Exit Sub
       
'if departure dates exist
     If lstDep.ListCount > 0 And lstDep.ListIndex > 0 Then
        If lbl(2).Tag = 1 Then  'if start and end date equal
            stDate = Trim(Left(lstDep.List(lstDep.ListIndex), InStr(lstDep.List(lstDep.ListIndex), "(") - 1))  'start date = departure date
            EDate = Trim(Left(lstDep.List(lstDep.ListIndex), InStr(lstDep.List(lstDep.ListIndex), "(") - 1))   'end date = departure date
        Else
            stDate = Trim(Left(lstDep.List(lstDep.ListIndex), InStr(lstDep.List(lstDep.ListIndex), "-") - 1))
            EDate = Trim(mId(lstDep.List(lstDep.ListIndex), InStr(lstDep.List(lstDep.ListIndex), "-") + 1, 12))
        End If
    End If
    
    'for all layout items in package
    For i = 1 To UBound(item_id)                        'Loop through each item
        flag = 1
        If lstDep.ListCount > 0 And lstDep.ListIndex > 0 Then
            If lbl(2).Tag = 1 And CDate(item_id(i).start_date) <> CDate("1/1/1900") And (CDate(DateAdd("d", item_id(i).start_day - 1, stDate)) < CDate(item_id(i).start_date) Or CDate(DateAdd("d", item_id(i).start_day - 1, stDate)) > CDate(item_id(i).end_date)) Then
                flag = 0    'Departure Dates
            ElseIf lbl(2).Tag <> 1 Then
                'If CDate(item_id(i).start_date) <> CDate("1/1/1900") And (CDate(DateAdd("d", item_id(i).start_day - 1, item_id(i).start_date)) > CDate(eDate) Or CDate(DateAdd("d", item_id(i).start_day - 1, item_id(i).end_date)) < CDate(stDate)) Then
                If CDate(item_id(i).start_date) <> CDate("1/1/1900") And (CDate(DateAdd("d", item_id(i).start_day - 1, item_id(i).start_date)) > CDate(DateAdd("d", item_id(i).start_day - 1, EDate)) Or CDate(item_id(i).end_date) < CDate(stDate)) Then
                    flag = 0    'Date Ranges
                End If
            End If
        End If
        
        'Get current day# (ignore pre & post accomodation)
        If (currDay <> item_id(i).start_day) And (item_id(i).start_day <> 0) And (item_id(i).start_day <> 99) Then
            currDay = item_id(i).start_day
        End If
        
        'ph 01.09.2005 Mod1865
        'Check day of departure
        
        'Load layout items based on day of departure
        If opt(0).Value <> True And flag = 1 Then
            If InStr(item_id(i).dow, "-") Then
                flag = 0
                
                Dim day_ptr, day_array()
                day_array() = Array("S", "M", "T", "W", "Q", "F", "J")
                day_ptr = 0
                
                If opt(2).Value = True Then
                    day_ptr = 0
                ElseIf opt(3).Value = True Then
                    day_ptr = 1
                ElseIf opt(4).Value = True Then
                    day_ptr = 2
                ElseIf opt(5).Value = True Then
                    day_ptr = 3
                ElseIf opt(6).Value = True Then
                    day_ptr = 4
                ElseIf opt(7).Value = True Then
                    day_ptr = 5
                ElseIf opt(1).Value = True Then
                    day_ptr = 6
                End If
                
                For j = 0 To UBound(day_array)
                    If InStr(item_id(i).dow, day_array(day_ptr)) And (currDay Mod 7 = j) Then
                        flag = 1
                    End If
                    
                    day_ptr = day_ptr + 1
                    If day_ptr = 7 Then
                        day_ptr = 0
                    End If
                Next j
                
            End If
        End If
        
        If flag = 1 Then    'if item is to be displayed
            For j = 0 To IIf(item_id(i).no_days <= 0, 1, item_id(i).no_days) - 1        'Loop through each day in each item
                If Len(nodeIndex(item_id(i).start_day + j)) > 0 Then
                    k = nodeIndex(item_id(i).start_day + j)
                    If (item_id(i).supplier_type = 1 Or item_id(i).supplier_type = 10 Or item_id(i).supplier_type = 12) And (trvDetail.Nodes(k).Key <> "Day0" Or trvDetail.Nodes(k).Key = "Day99") Then
                    'if supplier type is hotel or cruise or rail and node is pre or post accommodation
                        trvDetail.Nodes(k).Text = "Day " & Right(trvDetail.Nodes(k).Key, Len(trvDetail.Nodes(k).Key) - 3) & "   City: " & Trim(item_id(i).city_name)
                        'update node with day and location
                    End If
                    foundNode = False
                    If trvDetail.Nodes(k).Children > 0 Then
                        Set itemNode = trvDetail.Nodes(k).Child
                        For l = 1 To trvDetail.Nodes(k).Children
                            If Format(item_id(i).start_time, "Hh:Nn:Ss") < Format(item_id(itemNode.Tag).start_time, "Hh:Nn:Ss") Then
                                'if node time < layout time
                                foundNode = True
                                link_info = ""
                                If CInt(item_id(i).link_group) > 0 Then
                                    link_info = "  (G" & CStr(item_id(i).link_group) & ")"
                                End If
                                If CInt(item_id(i).link) > 0 Then
                                    link_info = link_info & "  (L" & CStr(Fix(item_id(i).link)) & ")"
                                End If
                                If InStr(1, item_id(i).link, ".") > 0 Then
                                    link_info = link_info & "  (D" & CStr(CInt(Split(Format(item_id(i).link, "0.000"), ".")(1))) & ")"
                                End If
                                If item_id(i).supplier_type = 0 Then
                                    Set itemNode = trvDetail.Nodes.Add(itemNode.Index, tvwPrevious, "P" & item_id(i).contract_id & "-" & item_id(i).start_day & "-" & item_id(i).start_time & "-" & j + 1 & "-" & item_id(i).start_date, item_id(i).item_desc & link_info, 2)
                                    ReDim Preserve arrLineColour(trvDetail.Nodes.count)
                                Else
                                    Set itemNode = trvDetail.Nodes.Add(itemNode.Index, tvwPrevious, , item_id(i).item_desc & link_info)
                                    ReDim Preserve arrLineColour(trvDetail.Nodes.count)
                                End If
                                arrLineColour(trvDetail.Nodes.count) = vbBlack
                                ' kt-mod APP-392
                                If InStr(1, link_info, "G") > 0 And item_id(i).supplier_id = 0 Then
                                    arrLineColour(trvDetail.Nodes.count) = vbMagenta
                                End If
                                If Trim$("(G" & CInt(item_id(i).link_group) & ")") = sCurrentPackageUpgradeGroup Then
                                    arrLineColour(trvDetail.Nodes.count) = vbBlue
                                End If
                                itemNode.ForeColor = arrLineColour(trvDetail.Nodes.count)
                                itemNode.Tag = i
                                Exit For
                            End If
                            Set itemNode = itemNode.Next
                        Next l
                    End If
                    If Not foundNode Then
                        link_info = ""
                        If CInt(item_id(i).link_group) > 0 Then
                            link_info = "  (G" & CStr(item_id(i).link_group) & ")"
                        End If
                        If CInt(item_id(i).link) > 0 Then
                            link_info = link_info & "  (L" & CStr(Fix(item_id(i).link)) & ")"
                        End If
                        If InStr(1, item_id(i).link, ".") > 0 Then
                            link_info = link_info & "  (D" & CStr(CInt(Split(Format(item_id(i).link, "0.000"), ".")(1))) & ")"
                        End If
                        
                        If item_id(i).supplier_type = 0 Then
                            Set itemNode = trvDetail.Nodes.Add(k, tvwChild, "P" & item_id(i).contract_id & "-" & item_id(i).start_day & "-" & item_id(i).start_time & "-" & j + 1 & "-" & item_id(i).start_date, item_id(i).item_desc & link_info, 2)
                            ReDim Preserve arrLineColour(trvDetail.Nodes.count)
                        Else
                            Set itemNode = trvDetail.Nodes.Add(k, tvwChild, , item_id(i).item_desc & link_info)
                            ReDim Preserve arrLineColour(trvDetail.Nodes.count)
                        End If
                        arrLineColour(trvDetail.Nodes.count) = vbBlack
                        ' kt-mod APP-392
                        'If InStr(1, link_info, "G") > 0 And item_id(i).supplier_id = 0 And item_id(i).start_date = "1/01/1900" Then
                        If InStr(1, link_info, "G") > 0 And item_id(i).supplier_id = 0 Then
                            arrLineColour(trvDetail.Nodes.count) = vbMagenta
                        End If
                        If Trim$("(G" & CInt(item_id(i).link_group) & ")") = sCurrentPackageUpgradeGroup Then
                            arrLineColour(trvDetail.Nodes.count) = vbBlue
                        End If
                        itemNode.ForeColor = arrLineColour(trvDetail.Nodes.count)
                        itemNode.Tag = i
                    End If
                End If
            Next j
            If item_id(i).supplier_type = 0 Then
                Call LoadSubLayout(item_id(i).contract_id, item_id(i).start_day, item_id(i).start_daya, trvDetail.Nodes.count - (IIf(item_id(i).no_days <= 0, 1, item_id(i).no_days) - 1))
            End If
        End If
    Next i
    
    txtSQL$ = "SELECT DISTINCT detail_day, itinerary_id, itinerary_time, start_date, end_date, days_of_week FROM package_detail WHERE package_id = " & grdPckg.RowData(grdPckg.row) & " ORDER BY detail_day, start_date, end_date"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        Do Until RECSET(0).EOF
            If stDate <> "" And stDate = EDate Then
                tmpStDate = DateAdd("d", CInt(RECSET(0)("detail_day") - 1), CDate(stDate))
                tmpEDate = DateAdd("d", CInt(RECSET(0)("detail_day") - 1), CDate(EDate))
            End If
            If Len(nodeIndex(RECSET(0)("detail_day"))) > 0 Then
                If stDate = "" And EDate = "" Then
                    i = nodeIndex(RECSET(0)("detail_day"))
                    Call trvDetail.Nodes.Add(trvDetail.Nodes(i).Key, tvwChild, "itin" & Format(RECSET(0)("detail_day")) & "::" & RECSET(0)("itinerary_id") & ":: StartDate :  " & RECSET(0)("start_date") & " EndDate :  " & RECSET(0)("end_date") & " WeekDays :  " & RECSET(0)("days_of_week"), "Itinerary: " & RECSET(0)("itinerary_id") & "   Time : " & RECSET(0)("itinerary_time") & "   Date :  " & Format(RECSET(0)("start_date"), gDateFmt) & " - " & Format(RECSET(0)("end_date"), gDateFmt) & "  Days : " & RECSET(0)("days_of_week"))
                    ReDim Preserve arrLineColour(trvDetail.Nodes.count)
                ElseIf stDate = EDate Then
                    If CDate(tmpStDate) >= CDate(RECSET(0)("start_date")) And CDate(tmpStDate) <= CDate(RECSET(0)("end_date")) Then
                        i = nodeIndex(RECSET(0)("detail_day"))
                        Call trvDetail.Nodes.Add(trvDetail.Nodes(i).Key, tvwChild, "itin" & Format(RECSET(0)("detail_day")) & "::" & RECSET(0)("itinerary_id") & ":: StartDate :  " & RECSET(0)("start_date") & " EndDate :  " & RECSET(0)("end_date") & " WeekDays :  " & RECSET(0)("days_of_week"), "Itinerary: " & RECSET(0)("itinerary_id") & "   Time : " & RECSET(0)("itinerary_time") & "   Date :  " & Format(RECSET(0)("start_date"), gDateFmt) & " - " & Format(RECSET(0)("end_date"), gDateFmt) & "  Days : " & RECSET(0)("days_of_week"))
                        ReDim Preserve arrLineColour(trvDetail.Nodes.count)
                    End If
                ElseIf (((CDate(RECSET(0)("start_date")) >= CDate(stDate) And CDate(RECSET(0)("start_date")) <= CDate(EDate)) Or (CDate(RECSET(0)("end_date")) >= CDate(stDate) And CDate(RECSET(0)("end_date")) <= CDate(EDate))) Or ((CDate(stDate) >= CDate(RECSET(0)("start_date")) And CDate(stDate) <= CDate(RECSET(0)("end_date"))) Or (CDate(EDate) >= CDate(RECSET(0)("start_date")) And CDate(EDate) <= CDate(RECSET(0)("end_date"))))) Then
                    i = nodeIndex(RECSET(0)("detail_day"))
                    Call trvDetail.Nodes.Add(trvDetail.Nodes(i).Key, tvwChild, "itin" & Format(RECSET(0)("detail_day")) & "::" & RECSET(0)("itinerary_id") & ":: StartDate :  " & RECSET(0)("start_date") & " EndDate :  " & RECSET(0)("end_date") & " WeekDays :  " & RECSET(0)("days_of_week"), "Itinerary: " & RECSET(0)("itinerary_id") & "   Time : " & RECSET(0)("itinerary_time") & "   Date :  " & Format(RECSET(0)("start_date"), gDateFmt) & " - " & Format(RECSET(0)("end_date"), gDateFmt) & "  Days : " & RECSET(0)("days_of_week"))
                    ReDim Preserve arrLineColour(trvDetail.Nodes.count)
                End If
            End If
            RECSET(0).MoveNext
        Loop
    End If

    ' Set the fore colour to black if it has not been flagged to be blue
    ' kt-mod APP-392
    For i = 1 To trvDetail.Nodes.count
        If arrLineColour(i) <> vbBlue And arrLineColour(i) <> vbMagenta Then
            arrLineColour(i) = vbBlack
        Else
            arrLineColour(i) = arrLineColour(i)
        End If
    Next
    
    
LL_END:
    Exit Sub
LL_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LL_END
    
End Sub

Private Sub LoadSubLayout(ByVal package_id As Long, ByVal start_day As Integer, ByVal start_daya As Integer, ByVal start_node As Integer)
'If a package has sub packages associated with it,
'this routine inserts these items into the Layout tree.
'package_id = package_id of sublayout item to add.
'start_day = day in package to begin adding sublayout item.
Dim txtSQL$
Dim ix As Integer
Dim j As Integer
Dim k As Integer
Dim l As Integer
Dim itemNode As Node
Dim tmpDays As Integer
Dim flag As Integer
Dim link_info As String
Dim stDate As String
Dim EDate As String
Dim tmpStDate As String
Dim tmpEDate As String
Dim lColor  As Long

     If lstDep.ListCount > 0 And lstDep.ListIndex > 0 Then
        If lbl(2).Tag = 1 Then  'if start and end date equal
            stDate = Trim(Left(lstDep.List(lstDep.ListIndex), InStr(lstDep.List(lstDep.ListIndex), "(") - 1))  'start date = departure date
            EDate = Trim(Left(lstDep.List(lstDep.ListIndex), InStr(lstDep.List(lstDep.ListIndex), "(") - 1))   'end date = departure date
        Else
            stDate = Trim(Left(lstDep.List(lstDep.ListIndex), InStr(lstDep.List(lstDep.ListIndex), "-") - 1))
            EDate = Trim(mId(lstDep.List(lstDep.ListIndex), InStr(lstDep.List(lstDep.ListIndex), "-") + 1, 12))
        End If
    End If
    
    tmpDays = 0
    For ix = 1 To UBound(sub_id)
        If sub_id(ix).package_id = package_id And sub_id(ix).start_daya = start_daya Then
            If sub_id(ix).no_days > 0 Then
                tmpDays = sub_id(ix).no_days - 1
            Else
                tmpDays = 0
            End If
            For j = 0 To tmpDays             'Loop through each day in each item
                k = start_node + j
                flag = 1
                'Days of week check
                If opt(0).Value <> True Then
                    If opt(1).Value = True Then
                        'Sunday starts on day 1!
                        If mId(sub_id(ix).dow, 1, 1) = "-" Then
                            flag = 0
                        End If
                    ElseIf opt(2).Value = True Then
                        'Monday starts on day 2!!
                        If mId(sub_id(ix).dow, 2, 1) = "-" Then
                            flag = 0
                        End If
                        'Tuesday starts on day 3!!
                    ElseIf opt(3).Value = True Then
                        If mId(sub_id(ix).dow, 3, 1) = "-" Then
                            flag = 0
                        End If
                        'Wednesday starts on day 4!!
                    ElseIf opt(4).Value = True Then
                        If mId(sub_id(ix).dow, 4, 1) = "-" Then
                            flag = 0
                        End If
                        'Thursday starts on day 5!!
                    ElseIf opt(5).Value = True Then
                        If mId(sub_id(ix).dow, 5, 1) = "-" Then
                            flag = 0
                        End If
                        'Friday starts on day 6!!
                    ElseIf opt(6).Value = True Then
                        If mId(sub_id(ix).dow, 6, 1) = "-" Then
                            flag = 0
                        End If
                        'Saturday starts on day 7!!
                    ElseIf opt(7).Value = True Then
                        If mId(sub_id(ix).dow, 7, 1) = "-" Then
                            flag = 0
                        End If
                    End If
                End If
                If flag = 1 Then
                    If trvDetail.Nodes(k).Children > 0 Then
                        Set itemNode = trvDetail.Nodes(k).Child
                        For l = 1 To trvDetail.Nodes(k).Children
                            link_info = ""
                            If CInt(sub_id(ix).link_group) > 0 Then
                                link_info = "  (G" & CStr(sub_id(ix).link_group) & ")"
                            End If
                            If CInt(sub_id(ix).link) > 0 Then
                                link_info = link_info & "  (L" & CStr(Fix(sub_id(ix).link)) & ")"
                            End If
                            If InStr(1, sub_id(ix).link, ".") > 0 Then
                                link_info = link_info & "  (D" & CStr(CInt(Split(Format(sub_id(ix).link, "0.000"), ".")(1))) & ")"
                            End If
                            Set itemNode = trvDetail.Nodes.Add(itemNode.Index, tvwPrevious, , sub_id(ix).item_desc & link_info)
                            ReDim Preserve arrLineColour(trvDetail.Nodes.count)
                            arrLineColour(trvDetail.Nodes.count) = vbBlack
                            itemNode.Tag = "sub" & ix
'                            If Trim$(sCurrentPackageUpgradeGroup) <> "" Then
'                                If Trim$(link_info) = sCurrentPackageUpgradeGroup Then
'                                    arrLineColour(trvDetail.Nodes.count) = vbRed
'                                End If
'                            End If
                            Exit For
                            Set itemNode = itemNode.Next
                        Next l
                    Else
                        link_info = ""
                        If CInt(sub_id(ix).link_group) > 0 Then
                            link_info = "  (G" & CStr(sub_id(ix).link_group) & ")"
                        End If
                        If CInt(sub_id(ix).link) > 0 Then
                            link_info = link_info & "  (L" & CStr(Fix(sub_id(ix).link)) & ")"
                        End If
                        If InStr(1, sub_id(ix).link, ".") > 0 Then
                            link_info = link_info & "  (D" & CStr(CInt(Split(Format(sub_id(ix).link, "0.000"), ".")(1))) & ")"
                        End If
                        Set itemNode = trvDetail.Nodes.Add(k, tvwChild, , sub_id(ix).item_desc & link_info)
                        itemNode.Tag = "sub" & ix
                        ReDim Preserve arrLineColour(trvDetail.Nodes.count)
                        arrLineColour(trvDetail.Nodes.count) = vbBlack
'                        If Trim$(sCurrentPackageUpgradeGroup) <> "" Then
'                            If Trim$(link_info) = sCurrentPackageUpgradeGroup Then
'                                arrLineColour(trvDetail.Nodes.count) = vbRed
'                            End If
'                        End If
                    End If
                    itemNode.ForeColor = arrLineColour(trvDetail.Nodes.count)
                End If
            Next j
        End If
    Next ix
    
    txtSQL$ = "SELECT DISTINCT detail_day, itinerary_id, itinerary_time, start_date, end_date, days_of_week FROM package_detail WHERE package_id = " & package_id & " ORDER BY detail_day, start_date, end_date"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        Do Until RECSET(0).EOF
            If stDate <> "" And stDate = EDate Then
                tmpStDate = DateAdd("d", CInt(RECSET(0)("detail_day") - 1), CDate(stDate))
                tmpEDate = DateAdd("d", CInt(RECSET(0)("detail_day") - 1), CDate(EDate))
            End If
            
            If stDate = "" And EDate = "" Then
                ix = RECSET(0)("detail_day") + start_node - 1
                Call trvDetail.Nodes.Add(ix, tvwChild, ix & "itin" & Format(RECSET(0)("detail_day")) & "::" & RECSET(0)("itinerary_id") & ":: StartDate :  " & RECSET(0)("start_date") & " EndDate :  " & RECSET(0)("end_date") & " WeekDays :  " & RECSET(0)("days_of_week"), "Itinerary: " & RECSET(0)("itinerary_id") & "   Time : " & RECSET(0)("itinerary_time") & "   Date :  " & Format(RECSET(0)("start_date"), gDateFmt) & " - " & Format(RECSET(0)("end_date"), gDateFmt) & "  Days : " & RECSET(0)("days_of_week"))
                ReDim Preserve arrLineColour(trvDetail.Nodes.count)
            ElseIf stDate = EDate Then
                If CDate(tmpStDate) >= CDate(RECSET(0)("start_date")) And CDate(tmpStDate) <= CDate(RECSET(0)("end_date")) Then
                    ix = RECSET(0)("detail_day") + start_node - 1
                    Call trvDetail.Nodes.Add(ix, tvwChild, ix & "itin" & Format(RECSET(0)("detail_day")) & "::" & RECSET(0)("itinerary_id") & ":: StartDate :  " & RECSET(0)("start_date") & " EndDate :  " & RECSET(0)("end_date") & " WeekDays :  " & RECSET(0)("days_of_week"), "Itinerary: " & RECSET(0)("itinerary_id") & "   Time : " & RECSET(0)("itinerary_time") & "   Date :  " & Format(RECSET(0)("start_date"), gDateFmt) & " - " & Format(RECSET(0)("end_date"), gDateFmt) & "  Days : " & RECSET(0)("days_of_week"))
                    ReDim Preserve arrLineColour(trvDetail.Nodes.count)
                End If
            ElseIf (((CDate(RECSET(0)("start_date")) >= CDate(stDate) And CDate(RECSET(0)("start_date")) <= CDate(EDate)) Or (CDate(RECSET(0)("end_date")) >= CDate(stDate) And CDate(RECSET(0)("end_date")) <= CDate(EDate))) Or ((CDate(stDate) >= CDate(RECSET(0)("start_date")) And CDate(stDate) <= CDate(RECSET(0)("end_date"))) Or (CDate(EDate) >= CDate(RECSET(0)("start_date")) And CDate(EDate) <= CDate(RECSET(0)("end_date"))))) Then
                ix = RECSET(0)("detail_day") + start_node - 1
                Call trvDetail.Nodes.Add(ix, tvwChild, ix & "itin" & Format(RECSET(0)("detail_day")) & "::" & RECSET(0)("itinerary_id") & ":: StartDate :  " & RECSET(0)("start_date") & " EndDate :  " & RECSET(0)("end_date") & " WeekDays :  " & RECSET(0)("days_of_week"), "Itinerary: " & RECSET(0)("itinerary_id") & "   Time : " & RECSET(0)("itinerary_time") & "   Date :  " & Format(RECSET(0)("start_date"), gDateFmt) & " - " & Format(RECSET(0)("end_date"), gDateFmt) & "  Days : " & RECSET(0)("days_of_week"))
                ReDim Preserve arrLineColour(trvDetail.Nodes.count)
            End If
            
            RECSET(0).MoveNext
        Loop
    End If
    
End Sub

Private Sub cmdDynamicPricing_Click()

    frmDPDynamicPricingMaintenance.txtFilterBy = CStr(grdPckg.RowData(grdPckg.row))
    frmDPDynamicPricingMaintenance.ccbFilterOption.ListIndex = 1
    frmDPDynamicPricingMaintenance.ccbFilterType.ListIndex = 1
    frmDPDynamicPricingMaintenance.Tag = Me.Tag
    frmDPDynamicPricingMaintenance.Show 1
    
End Sub

Private Sub cmdMain_Click(Index As Integer)
    Select Case Index
    Case 1:   'save
        Call daymnu_Click(4)
    Case 2:   'DO NOT save
        Call daymnu_Click(5)
    End Select
End Sub





Private Sub daymnu_Click(Index As Integer)
Dim txtSQL$, itin$
Dim sDay As Integer
Dim pckg_id As Long
Dim bday As Integer
Dim eday As Integer
Dim cnt As Integer
Dim i As Integer
Dim j As Integer
Dim k As Integer
Dim m As Integer
Dim det_day As Integer
Dim rcds&
Dim change As Boolean
Dim pre As Boolean
Dim post As Boolean
Dim reply&
Dim X As Integer
Dim cib     As New clsInputBox
Dim mr      As VbMsgBoxResult
Dim delItems() As Integer
Dim txtSQL2 As String
Dim sBusinessRulesInvalid   As String
Dim sError  As String

    If Val(grdPckg.RowData(grdPckg.row)) <= 0 Then Exit Sub
    
    Select Case Index
    Case 0:     'Add Layout Item
        gMODIFY = False
        load frmAddLay1
        iInitialOptionGroup = 0 ' Set default value when adding a new layout item
        frmAddLay1.Caption = "Add " & frmAddLay1.Caption & " [" & Format(grdPckg.RowData(grdPckg.row)) & "]"
        frmAddLay1.cmbAir.Tag = "RD"
        frmAddLay1.Tag = grdPckg.RowData(grdPckg.row)
        frmAddLay1.Show vbModal
        
        If gCHANGEPACKAGE Then
            ' Check if we are a Sub Package, belong to a Package Upgrade Group and still meet the business rules
            'If Not CheckPackageInfo Then Exit Sub
                
            txtSQL = ""
            For i = 1 To frmAddLay1.grdDate.Rows - 1
                If UBound(item_id) < 1 Then
                    ReDim item_id(1)
                Else
                    ReDim Preserve item_id(UBound(item_id) + 1)
                End If
                If i = 1 Then
                    item_id(UBound(item_id)).counter = item_id(UBound(item_id) - 1).counter + 1
                Else
                    item_id(UBound(item_id)).counter = item_id(UBound(item_id) - 1).counter
                End If
                
                item_id(UBound(item_id)).package_id = 0
                item_id(UBound(item_id)).contract_id = frmAddLay1.btnOpt(0).Tag
                item_id(UBound(item_id)).supplier_id = frmAddLay1.txtSup.Tag
                item_id(UBound(item_id)).supplier_name = frmAddLay1.txtSup.Text
                item_id(UBound(item_id)).supplier_type = frmAddLay1.cmb.Tag
                If frmAddLay1.cmb.ItemData(frmAddLay1.cmb.ListIndex) = 9 Then   'If air
                    If frmAddLay1.cmbAirport(0).ListIndex > -1 Then
                        item_id(UBound(item_id)).room_type_id = frmAddLay1.cmbAirport(0).ItemData(frmAddLay1.cmbAirport(0).ListIndex)
                    Else
                        item_id(UBound(item_id)).room_type_id = 0
                    End If
                    If frmAddLay1.cmbAirport(1).ListIndex > -1 Then
                        item_id(UBound(item_id)).code1 = frmAddLay1.cmbAirport(1).ItemData(frmAddLay1.cmbAirport(1).ListIndex)
                    Else
                        item_id(UBound(item_id)).code1 = 0
                    End If
                    item_id(UBound(item_id)).comments = "CON:" & Trim(Format(frmAddLay1.txtItem(13).Text))
                    item_id(UBound(item_id)).air_type = Trim(frmAddLay1.cmbAir.Tag)
                    item_id(UBound(item_id)).Class = Trim(Format(frmAddLay1.txtClass.Text))
                    item_id(UBound(item_id)).flight = Trim(Format(frmAddLay1.txtFlight.Text))
                    If frmAddLay1.txtItem(10).Text = "" Then
                        item_id(UBound(item_id)).link = 0
                    Else
                        item_id(UBound(item_id)).link = frmAddLay1.txtItem(10).Text
                    End If
                    item_id(UBound(item_id)).link_group = 0
                    item_id(UBound(item_id)).link_text = ""
                    item_id(UBound(item_id)).office_id = frmAddLay1.cmbAirOffice.ItemData(frmAddLay1.cmbAirOffice.ListIndex)  'kc mod 142
                    If frmAddLay1.cmbAirDept.ItemData(frmAddLay1.cmbAirDept.ListIndex) > 0 Then 'kc mod 142
                        item_id(UBound(item_id)).department_id = frmAddLay1.cmbAirDept.ItemData(frmAddLay1.cmbAirDept.ListIndex)  'kc mod 142
                    Else
                        item_id(UBound(item_id)).department_id = 0  'kc mod 142
                    End If
                Else    'Not an air layout item
                    If frmAddLay1.cmb1.enabled = True And frmAddLay1.cmb1.ListIndex > -1 Then
                        item_id(UBound(item_id)).room_type_id = frmAddLay1.cmb1.ItemData(frmAddLay1.cmb1.ListIndex)
                    Else
                        item_id(UBound(item_id)).room_type_id = 0
                    End If
                    If frmAddLay1.cmb2.enabled = True And frmAddLay1.cmb2.ListIndex > -1 Then
                        item_id(UBound(item_id)).code1 = frmAddLay1.cmb2.ItemData(frmAddLay1.cmb2.ListIndex)
                    Else
                        item_id(UBound(item_id)).code1 = 0
                    End If
                    item_id(UBound(item_id)).comments = Trim(frmAddLay1.txtItem(1).Text)
                    item_id(UBound(item_id)).air_type = "R"
                    item_id(UBound(item_id)).Class = 0
                    item_id(UBound(item_id)).flight = 0
                    If frmAddLay1.txtItem(8).Text = "" Then
                        item_id(UBound(item_id)).link = 0
                    Else
                        item_id(UBound(item_id)).link = CInt(frmAddLay1.txtItem(8).Text) + (CInt(frmAddLay1.txtItem(18).Text) / 1000)
                    End If
                    item_id(UBound(item_id)).link_group = frmAddLay1.txtItem(11).Text
                    item_id(UBound(item_id)).link_text = frmAddLay1.txtItem(12).Text
                    item_id(UBound(item_id)).office_id = frmAddLay1.cmbOffice.ItemData(frmAddLay1.cmbOffice.ListIndex)  'kc mod 142
                    
                    If frmAddLay1.cmbDept.ItemData(frmAddLay1.cmbDept.ListIndex) > 0 Then 'kc mod 142
                        item_id(UBound(item_id)).department_id = frmAddLay1.cmbDept.ItemData(frmAddLay1.cmbDept.ListIndex)  'kc mod 142
                    Else
                        item_id(UBound(item_id)).department_id = 0  'kc mod142
                    End If
                End If
                item_id(UBound(item_id)).start_day = frmAddLay1.txtItem(0).Text
                item_id(UBound(item_id)).UTC_offset = frmAddLay1.txtItem(17).Text   'kc UTC
                If Len(Trim(frmAddLay1.grdDate.TextMatrix(1, 1))) > 0 Then
                    item_id(UBound(item_id)).start_date = frmAddLay1.grdDate.TextMatrix(i, 1)
                    item_id(UBound(item_id)).end_date = frmAddLay1.grdDate.TextMatrix(i, 2)
                    item_id(UBound(item_id)).dow = frmAddLay1.grdDate.TextMatrix(i, 3)
                Else
                    item_id(UBound(item_id)).start_date = Format("1/1/1900", gDateFmt)
                    item_id(UBound(item_id)).end_date = Format("1/1/1900", gDateFmt)
                    item_id(UBound(item_id)).dow = "SMTWQFJ"
                End If
                item_id(UBound(item_id)).start_time = Format(Trim(frmAddLay1.txtItem(4).Text), "00") & ":" & Format(Trim(frmAddLay1.txtItem(15).Text), "00") & ":" & Format(Trim(frmAddLay1.txtItem(16).Text), "00")
                
                item_id(UBound(item_id)).no_days = frmAddLay1.txtItem(2).Text
                If frmAddLay1.txtItem(3).enabled = True Then
                    item_id(UBound(item_id)).est_cost = frmAddLay1.txtItem(3).Text
                Else
                    item_id(UBound(item_id)).est_cost = 0
                End If
                item_id(UBound(item_id)).item_type = frmAddLay1.cmbType.Tag
                item_id(UBound(item_id)).invoice = frmAddLay1.chkInv.Value
                If frmAddLay1.optvch(0).Value = True Then
                    item_id(UBound(item_id)).voucher = 0
                ElseIf frmAddLay1.optvch(1).Value = True Then
                    item_id(UBound(item_id)).voucher = 1
                Else
                    item_id(UBound(item_id)).voucher = 2
                End If
                item_id(UBound(item_id)).pool_code = frmAddLay1.txtItem(6).Text
                item_id(UBound(item_id)).comments2 = Trim(frmAddLay1.txtItem(9).Text)
                item_id(UBound(item_id)).non_comm = frmAddLay1.txtItem(5).Text
                item_id(UBound(item_id)).consolidate = frmAddLay1.chkConsolidate.Value
                item_id(UBound(item_id)).div_pax = frmAddLay1.txtItem(7).Text
                If frmAddLay1.chkEx.Value = 1 Then
                    item_id(UBound(item_id)).extend = 2
                End If
                item_id(UBound(item_id)).gst_tax = Val(frmAddLay1.txtItem(14).Text)
                If frmAddLay1.cmb.ItemData(frmAddLay1.cmb.ListIndex) = 0 Then
                    item_id(UBound(item_id)).currency_code = ""
                Else
                    item_id(UBound(item_id)).currency_code = Left(Trim(frmAddLay1.cmbCurr.Text), 3)
                End If
                If frmAddLay1.cmbCity.enabled = False Then
                    item_id(UBound(item_id)).city_id = 0
                Else
                    item_id(UBound(item_id)).city_id = frmAddLay1.cmbCity.ItemData(frmAddLay1.cmbCity.ListIndex)
                End If

                item_id(UBound(item_id)).price_build = frmAddLay1.chkPrice.Value    'kc Pricing 15/10/01
                If frmAddLay1.optItin(1).Value = True Then
                    item_id(UBound(item_id)).itin_ID = "PU-" & Trim(frmAddLay1.txtItin.Text)
                Else
                item_id(UBound(item_id)).itin_ID = frmAddLay1.txtItin.Text
                End If
                item_id(UBound(item_id)).address = Trim(Format(frmAddLay1.txtItem(19).Text))
                item_id(UBound(item_id)).use_pckg_comm = frmAddLay1.chkPckgComm.Value
                item_id(UBound(item_id)).layout_desc = Trim(Format(frmAddLay1.txtItem(20).Text))
                Select Case item_id(UBound(item_id)).supplier_type
                Case 0:
                    txtSQL$ = "SELECT pckg_description FROM package_header WHERE package_id = " & item_id(UBound(item_id)).contract_id
                    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                        item_id(UBound(item_id)).item_desc = "Package: " & RECSET(0)("pckg_description") & " (" & item_id(UBound(item_id)).item_type & ")"
                    End If
                Case 1, 8, 10, 12:
                    txtSQL$ = "SELECT lookup.description, name FROM lookup, supplier WHERE supplier_id = " & item_id(UBound(item_id)).supplier_id & " AND type = 'CONTRACT TYPE' AND id = " & item_id(UBound(item_id)).supplier_type
                    If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
                        item_id(UBound(item_id)).item_desc = RECSET(0)("description") & ": " & RECSET(0)("name") & " (" & item_id(UBound(item_id)).item_type & ")"
                    End If
                    
                Case Else:
                    If item_id(UBound(item_id)).contract_id > 0 Then
                        txtSQL$ = "SELECT lookup.description, contract.description AS name FROM contract, lookup WHERE contract_id = " & item_id(UBound(item_id)).contract_id & "  AND type = 'CONTRACT TYPE' AND id = " & item_id(UBound(item_id)).supplier_type
                        If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
                            item_id(UBound(item_id)).item_desc = RECSET(0)("description") & ": " & RECSET(0)("name") & " (" & item_id(UBound(item_id)).item_type & ")"
                        End If
                    Else
                        txtSQL$ = "SELECT lookup.description, name FROM lookup, supplier WHERE supplier_id = " & item_id(UBound(item_id)).supplier_id & " AND type = 'CONTRACT TYPE' AND id = " & item_id(UBound(item_id)).supplier_type
                        If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
                            item_id(UBound(item_id)).item_desc = RECSET(0)("description") & ": " & RECSET(0)("name") & " (" & item_id(UBound(item_id)).item_type & ") " & item_id(UBound(item_id)).comments
                        End If
                    End If
                End Select
                RECSET(0).Close
                
                'Record the package layout changes
                txtSQL2 = txtSQL2 & ";INSERT INTO dbo.package_detail_supplier_change (package_id, action_code, usr_id, creation_date " & _
                                                                                    ", contract_id, supplier_id, room_type_id, code1 " & _
                                                                                    ", supplier_type, class, flight_no, start_date, start_time, no_days, est_cost " & _
                                                                                    ", item_type, invoice, voucher, pool_code, comments, non_commission, consolidate_mul " & _
                                                                                    ", div_pax, extend_stay, air_detail, link_id, comments2, start_day, end_date " & _
                                                                                    ", link_group, link_text, gst_tax, currency_code, days_of_week, office_id, department_id " & _
                                                                                    ", UTC_offset, price_build, city_id, itinerary_id, service_address, use_pckg_comm, layout_desc)"
                txtSQL2 = txtSQL2 & " VALUES (" & grdPckg.RowData(grdPckg.row) & ", 'I', '" & FixQuote(gUSRID) & "', getdate() " & _
                                                                                    ", " & item_id(UBound(item_id)).contract_id & ", " & item_id(UBound(item_id)).supplier_id & ", " & item_id(UBound(item_id)).room_type_id & ", " & item_id(UBound(item_id)).code1 & ", " & item_id(UBound(item_id)).supplier_type & ", '" & item_id(UBound(item_id)).Class & "', " & item_id(UBound(item_id)).flight & _
                                                                                    ", '" & item_id(UBound(item_id)).start_date & "', '" & item_id(UBound(item_id)).start_time & "', " & item_id(UBound(item_id)).no_days & ", " & item_id(UBound(item_id)).est_cost & ", '" & item_id(UBound(item_id)).item_type & "', " & item_id(UBound(item_id)).invoice & ", " & item_id(UBound(item_id)).voucher & ", '" & FixQuote(item_id(UBound(item_id)).pool_code) & "'" & _
                                                                                    ", '" & FixQuote(item_id(UBound(item_id)).comments) & "', " & item_id(UBound(item_id)).non_comm & ", " & item_id(UBound(item_id)).consolidate & ", " & item_id(UBound(item_id)).div_pax & ", " & item_id(UBound(item_id)).extend & ", '" & item_id(UBound(item_id)).air_type & "', " & item_id(UBound(item_id)).link & _
                                                                                    ", '" & FixQuote(item_id(UBound(item_id)).comments2) & "', " & item_id(UBound(item_id)).start_day & ", '" & item_id(UBound(item_id)).end_date & "', " & item_id(UBound(item_id)).link_group & ", '" & FixQuote(item_id(UBound(item_id)).link_text) & "', " & item_id(UBound(item_id)).gst_tax & ", '" & item_id(UBound(item_id)).currency_code & "', '" & item_id(UBound(item_id)).dow & "'" & _
                                                                                    ", " & item_id(UBound(item_id)).office_id & ", " & item_id(UBound(item_id)).department_id & ", " & item_id(UBound(item_id)).UTC_offset & ", " & item_id(UBound(item_id)).price_build & ", " & item_id(UBound(item_id)).city_id & ", '" & FixQuote(item_id(UBound(item_id)).itin_ID) & "', '" & FixQuote(item_id(UBound(item_id)).address) & "'" & _
                                                                                    ", " & item_id(UBound(item_id)).use_pckg_comm & ", '" & FixQuote(item_id(UBound(item_id)).layout_desc) & "')"
            Next i
            
            'Record the package layout changes
            If ATTEMPT(0, TRANSACTION, txtSQL2, False) < 0 Then
                Call MsgBox("Unable to save layout item. If problem persists please contact HelpDesk.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            
            If item_id(UBound(item_id)).supplier_type = 0 Then
                j = 0
                For i = 1 To UBound(sub_id)
                    If sub_id(i).package_id = item_id(UBound(item_id)).contract_id Then
                        j = 1
                        Exit For
                    End If
                Next i
                
                If j = 0 Then
                    txtSQL$ = "EXEC usp_get_package_subpackage_items " & item_id(UBound(item_id)).contract_id
                    'txtSQL$ = "SELECT package_detail_supplier_view1.*, isnull(supplier.name, '') as supplier_name FROM package_detail_supplier_view1 LEFT JOIN supplier ON package_detail_supplier_view1.supplier_id = supplier.supplier_id WHERE package_id = " & item_id(UBound(item_id)).contract_id & " ORDER BY start_day, CONVERT(datetime, start_time), supplier_type, contract_id, package_detail_supplier_view1.supplier_id, room_type_id, code1, start_date, end_date"
                    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
                    If rcds& > 0 Then
                        i = 0
                        j = 0
                        k = UBound(sub_id)
                        Do Until RECSET(0).EOF
                            If i = 0 Or item_id(i).contract_id <> RECSET(0)("contract_id") Or item_id(i).supplier_id <> RECSET(0)("supplier_id") Or item_id(i).supplier_type <> RECSET(0)("supplier_type") Or item_id(i).room_type_id <> RECSET(0)("room_type_id") Or item_id(i).code1 <> RECSET(0)("code1") Or item_id(i).start_day <> RECSET(0)("start_day") Or item_id(i).start_time <> RECSET(0)("start_time") Then
                                j = j + 1
                            End If
                            k = k + 1
                            ReDim Preserve sub_id(k)
                            sub_id(k).counter = j
                            sub_id(k).package_id = item_id(UBound(item_id)).contract_id
                            sub_id(k).contract_id = RECSET(0)("contract_id")
                            sub_id(k).supplier_id = RECSET(0)("supplier_id")
                            sub_id(k).supplier_name = RECSET(0)("supplier_name")
                            sub_id(k).supplier_type = RECSET(0)("supplier_type")
                            sub_id(k).room_type_id = RECSET(0)("room_type_id")
                            sub_id(k).code1 = RECSET(0)("code1")
                            sub_id(k).start_day = RECSET(0)("start_day")
                            sub_id(k).start_date = RECSET(0)("start_date")
                            sub_id(k).end_date = RECSET(0)("end_date")
                            sub_id(k).start_time = RECSET(0)("start_time")
                            sub_id(k).no_days = RECSET(0)("no_days")
                            sub_id(k).extend = RECSET(0)("extend_stay")
                            sub_id(k).est_cost = RECSET(0)("est_cost")
                            sub_id(k).item_type = RECSET(0)("item_type")
                            sub_id(k).invoice = RECSET(0)("invoice")
                            sub_id(k).voucher = RECSET(0)("voucher")
                            sub_id(k).pool_code = RECSET(0)("pool_code")
                            sub_id(k).comments = RECSET(0)("comments")
                            sub_id(k).comments2 = RECSET(0)("comments2")
                            sub_id(k).non_comm = RECSET(0)("non_commission")
                            sub_id(k).consolidate = RECSET(0)("consolidate_mul")
                            sub_id(k).div_pax = RECSET(0)("div_pax")
                            sub_id(k).air_type = Format(RECSET(0)("air_detail"))
                            sub_id(k).Class = Format(RECSET(0)("class"))
                            sub_id(k).flight = RECSET(0)("flight_no")
                            sub_id(k).link = Val(Format(RECSET(0)("link_id")))
                            sub_id(k).link_group = RECSET(0)("link_group")
                            sub_id(k).link_text = RECSET(0)("link_text")
                            sub_id(k).gst_tax = RECSET(0)("gst_tax")
                            sub_id(k).currency_code = RECSET(0)("currency_code")
                            sub_id(k).dow = RECSET(0)("days_of_week")
                            sub_id(k).city_id = RECSET(0)("city_id")
                            sub_id(k).item_desc = Trim(RECSET(0)("item_desc"))
                            sub_id(k).office_id = frmAddLay1.cmbOffice.ItemData(frmAddLay1.cmbOffice.ListIndex) 'kc mod 142
                            sub_id(k).department_id = frmAddLay1.cmbDept.ItemData(frmAddLay1.cmbDept.ListIndex) 'kc mod 142
                            sub_id(k).UTC_offset = frmAddLay1.cmbDept.ItemData(frmAddLay1.txtItem(17).Text)  'kc UTC
                            sub_id(k).price_build = frmAddLay1.chkPrice.Value 'kc Pricing 15/10/01
                            If frmAddLay1.optItin(1).Value = True Then
                                sub_id(k).itin_ID = "PU-" & Trim(frmAddLay1.txtItin.Text)
                            Else
                            sub_id(k).itin_ID = frmAddLay1.txtItin.Text
                            End If
                            sub_id(k).address = Format(RECSET(0)("service_address"))
                            sub_id(k).use_pckg_comm = RECSET(0)("use_pckg_comm")
                            sub_id(k).layout_desc = RECSET(0)("layout_desc")
                            sub_id(k).start_daya = RECSET(0)("start_daya")
                            RECSET(0).MoveNext
                        Loop
                    End If
                End If
            End If
            Unload frmAddLay1
            Set frmAddLay1 = Nothing
            
            Call LoadLayout
            
            
            If prvModify Then
                cmdMain(1).enabled = True
                cmdMain(2).enabled = True
            End If
            For i = 0 To 6
                If i <> 3 And i <> 1 Then
                    mnu(i).enabled = False
                End If
            Next
            grdPckg.enabled = False
            daymnu(4).enabled = True
            daymnu(5).enabled = True
        End If
                
    Case 1:     'Delete Layout Item
       
        If trvDetail.SelectedItem Is Nothing Then Exit Sub
       
        ' Check if the layout item being deleted is the Package Upgrade Option, if it is warn the user
        If iCurrentUpgradeOptionGroup <> 0 Then
            If Val(item_id(Val(trvDetail.Nodes(trvDetail.SelectedItem.Index).Tag)).link_group) = iCurrentUpgradeOptionGroup Then
                If MsgBox("The item you are about to delete is the Package Upgrade Option" & vbCrLf & "Do you also want to delete the Package Upgrade Group?", vbYesNo, "Delete Layout Item") = vbNo Then
                    iNewPackageUpgradeGroup = iCurrentUpgradeOptionGroup
                Else
                    iNewPackageUpgradeGroup = 0
                    bClearPackageUpgradeGroup = True
                End If
            End If
        End If

        'ph mod1533 31.05.2003 Add facility to delete multiple layout items
        txtSQL2 = ""
        ReDim delItems(0)
        For j = 1 To trvDetail.Nodes.count
            If trvDetail.Nodes(j).checked Then
                ReDim Preserve delItems(UBound(delItems) + 1)
                delItems(UBound(delItems)) = item_id(Val(trvDetail.Nodes(j).Tag)).counter
                
                'Record the package layout changes
                txtSQL2 = txtSQL2 & ";INSERT INTO dbo.package_detail_supplier_change (package_id, action_code, usr_id, creation_date " & _
                                                                                    ", contract_id, supplier_id, room_type_id, code1 " & _
                                                                                    ", supplier_type, class, flight_no, start_date, start_time, no_days, est_cost " & _
                                                                                    ", item_type, invoice, voucher, pool_code, comments, non_commission, consolidate_mul " & _
                                                                                    ", div_pax, extend_stay, air_detail, link_id, comments2, start_day, end_date " & _
                                                                                    ", link_group, link_text, gst_tax, currency_code, days_of_week, office_id, department_id " & _
                                                                                    ", UTC_offset, price_build, city_id, itinerary_id, service_address, use_pckg_comm, layout_desc)"
                txtSQL2 = txtSQL2 & " VALUES (" & grdPckg.RowData(grdPckg.row) & ", 'D', '" & FixQuote(gUSRID) & "', getdate() " & _
                                                                                    ", " & item_id(Val(trvDetail.Nodes(j).Tag)).contract_id & ", " & item_id(Val(trvDetail.Nodes(j).Tag)).supplier_id & ", " & item_id(Val(trvDetail.Nodes(j).Tag)).room_type_id & ", " & item_id(Val(trvDetail.Nodes(j).Tag)).code1 & _
                                                                                    ", " & item_id(Val(trvDetail.Nodes(j).Tag)).supplier_type & ", '" & item_id(Val(trvDetail.Nodes(j).Tag)).Class & "', " & item_id(Val(trvDetail.Nodes(j).Tag)).flight & _
                                                                                    ", '" & item_id(Val(trvDetail.Nodes(j).Tag)).start_date & "', '" & item_id(Val(trvDetail.Nodes(j).Tag)).start_time & "', " & item_id(Val(trvDetail.Nodes(j).Tag)).no_days & ", " & item_id(Val(trvDetail.Nodes(j).Tag)).est_cost & ", '" & item_id(Val(trvDetail.Nodes(j).Tag)).item_type & "', " & item_id(Val(trvDetail.Nodes(j).Tag)).invoice & ", " & item_id(Val(trvDetail.Nodes(j).Tag)).voucher & ", '" & FixQuote(item_id(Val(trvDetail.Nodes(j).Tag)).pool_code) & "'" & _
                                                                                    ", '" & FixQuote(item_id(Val(trvDetail.Nodes(j).Tag)).comments) & "', " & item_id(Val(trvDetail.Nodes(j).Tag)).non_comm & ", " & item_id(Val(trvDetail.Nodes(j).Tag)).consolidate & ", " & item_id(Val(trvDetail.Nodes(j).Tag)).div_pax & ", " & item_id(Val(trvDetail.Nodes(j).Tag)).extend & ", '" & item_id(Val(trvDetail.Nodes(j).Tag)).air_type & "', " & item_id(Val(trvDetail.Nodes(j).Tag)).link & _
                                                                                    ", '" & FixQuote(item_id(Val(trvDetail.Nodes(j).Tag)).comments2) & "', " & item_id(Val(trvDetail.Nodes(j).Tag)).start_day & ", '" & item_id(Val(trvDetail.Nodes(j).Tag)).end_date & "', " & item_id(Val(trvDetail.Nodes(j).Tag)).link_group & ", '" & FixQuote(item_id(Val(trvDetail.Nodes(j).Tag)).link_text) & "', " & item_id(Val(trvDetail.Nodes(j).Tag)).gst_tax & ", '" & item_id(Val(trvDetail.Nodes(j).Tag)).currency_code & "', '" & item_id(Val(trvDetail.Nodes(j).Tag)).dow & "'" & _
                                                                                    ", " & item_id(Val(trvDetail.Nodes(j).Tag)).office_id & ", " & item_id(Val(trvDetail.Nodes(j).Tag)).department_id & ", " & item_id(Val(trvDetail.Nodes(j).Tag)).UTC_offset & ", " & item_id(Val(trvDetail.Nodes(j).Tag)).price_build & ", " & item_id(Val(trvDetail.Nodes(j).Tag)).city_id & ", '" & FixQuote(item_id(Val(trvDetail.Nodes(j).Tag)).itin_ID) & "', '" & FixQuote(item_id(Val(trvDetail.Nodes(j).Tag)).address) & "'" & _
                                                                                    ", " & item_id(Val(trvDetail.Nodes(j).Tag)).use_pckg_comm & ", '" & FixQuote(item_id(Val(trvDetail.Nodes(j).Tag)).layout_desc) & "')"
            End If
        Next j
        
        If UBound(delItems) > 0 Then
            If MsgBox("Are you sure you want to DELETE these Items ?", vbYesNo, GetAppTitle) = vbNo Then Exit Sub
        Else
            ReDim delItems(1)
            delItems(1) = item_id(Val(trvDetail.SelectedItem.Tag)).counter
            If MsgBox("Are you sure you want to DELETE this Item ?", vbYesNo, GetAppTitle) = vbNo Then Exit Sub
        End If
        
        'Record the package layout changes
        If ATTEMPT(0, TRANSACTION, txtSQL2, False) < 0 Then
            Call MsgBox("Unable to delete layout item. If problem persists please contact HelpDesk.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        For j = 1 To UBound(delItems)
            For i = 1 To UBound(item_id)
                If i > UBound(item_id) Then Exit For
                If item_id(i).counter = delItems(j) Then
                    For m = i To UBound(item_id) - 1
                        item_id(m).counter = item_id(m + 1).counter
                        item_id(m).package_id = item_id(m + 1).package_id
                        item_id(m).contract_id = item_id(m + 1).contract_id
                        item_id(m).supplier_id = item_id(m + 1).supplier_id
                        item_id(m).supplier_name = item_id(m + 1).supplier_name
                        item_id(m).supplier_type = item_id(m + 1).supplier_type
                        item_id(m).room_type_id = item_id(m + 1).room_type_id
                        item_id(m).code1 = item_id(m + 1).code1
                        item_id(m).start_day = item_id(m + 1).start_day
                        item_id(m).start_date = item_id(m + 1).start_date
                        item_id(m).end_date = item_id(m + 1).end_date
                        item_id(m).start_time = item_id(m + 1).start_time
                        item_id(m).no_days = item_id(m + 1).no_days
                        item_id(m).extend = item_id(m + 1).extend
                        item_id(m).est_cost = item_id(m + 1).est_cost
                        item_id(m).item_type = item_id(m + 1).item_type
                        item_id(m).invoice = item_id(m + 1).invoice
                        item_id(m).voucher = item_id(m + 1).voucher
                        item_id(m).pool_code = item_id(m + 1).pool_code
                        item_id(m).comments = item_id(m + 1).comments
                        item_id(m).comments2 = item_id(m + 1).comments2
                        item_id(m).non_comm = item_id(m + 1).non_comm
                        item_id(m).consolidate = item_id(m + 1).consolidate
                        item_id(m).div_pax = item_id(m + 1).div_pax
                        item_id(m).air_type = item_id(m + 1).air_type
                        item_id(m).Class = item_id(m + 1).Class
                        item_id(m).flight = item_id(m + 1).flight
                        item_id(m).link = item_id(m + 1).link
                        item_id(m).link_group = item_id(m + 1).link_group
                        item_id(m).link_text = item_id(m + 1).link_text
                        item_id(m).gst_tax = item_id(m + 1).gst_tax
                        item_id(m).currency_code = item_id(m + 1).currency_code
                        item_id(m).dow = item_id(m + 1).dow
                        item_id(m).item_desc = item_id(m + 1).item_desc
                        item_id(m).city_id = item_id(m + 1).city_id
                        item_id(m).office_id = item_id(m + 1).office_id     'kc mod 142
                        item_id(m).department_id = item_id(m + 1).department_id 'kc mod 142
                        item_id(m).UTC_offset = item_id(m + 1).UTC_offset 'kc UTC
                        item_id(m).price_build = item_id(m + 1).price_build 'kc Pricing 15/10/01
                        item_id(m).itin_ID = item_id(m + 1).itin_ID
                        item_id(m).address = item_id(m + 1).address
                        item_id(m).use_pckg_comm = item_id(m + 1).use_pckg_comm
                        item_id(m).layout_desc = item_id(m + 1).layout_desc
                        item_id(m).city_name = item_id(m + 1).city_name
                        item_id(m).start_daya = item_id(m + 1).start_daya
                    Next m
                    ReDim Preserve item_id(UBound(item_id) - 1)
                End If
            Next i
        Next j
        Call LoadLayout
                
        If prvModify Then
            cmdMain(1).enabled = True
            cmdMain(2).enabled = True
        End If
        For i = 0 To 6
            If i <> 3 And i <> 1 Then
                mnu(i).enabled = False
            End If
        Next
        grdPckg.enabled = False
        daymnu(4).enabled = True
        daymnu(5).enabled = True
        
    Case 2:     'Modify Layout Item
        If trvDetail.SelectedItem Is Nothing Then Exit Sub
        
        If Len(Trim(trvDetail.SelectedItem.Tag)) <= 0 Then Exit Sub
        gMODIFY = True
        
        load frmAddLay1
        frmAddLay1.Tag = grdPckg.RowData(grdPckg.row)
        frmAddLay1.Caption = "Modify " & frmAddLay1.Caption & " [" & Format(grdPckg.Text) & "]"
        
        If item_id(Val(trvDetail.SelectedItem.Tag)).contract_id > 0 Then
            If item_id(Val(trvDetail.SelectedItem.Tag)).supplier_type = 0 Then
                frmAddLay1.lbl(11).Tag = "P"
            Else
                frmAddLay1.lbl(11).Tag = "C"
            End If
            frmAddLay1.btnOpt(0).Tag = item_id(Val(trvDetail.SelectedItem.Tag)).contract_id
            gCHANGEITEM = True
        Else
            frmAddLay1.btnOpt(0).Tag = 0
            gCHANGEITEM = False
        End If
        
        frmAddLay1.cmb.Tag = item_id(Val(trvDetail.SelectedItem.Tag)).supplier_type
        frmAddLay1.txtSup.Tag = item_id(Val(trvDetail.SelectedItem.Tag)).supplier_id
        frmAddLay1.lbl(5).Tag = item_id(Val(trvDetail.SelectedItem.Tag)).room_type_id
        frmAddLay1.lbl(4).Tag = item_id(Val(trvDetail.SelectedItem.Tag)).code1
        frmAddLay1.lbl(18).Tag = item_id(Val(trvDetail.SelectedItem.Tag)).city_id
        frmAddLay1.lbl(25).Caption = item_id(Val(trvDetail.SelectedItem.Tag)).supplier_id
        frmAddLay1.lbl(24).Caption = item_id(Val(trvDetail.SelectedItem.Tag)).contract_id
        frmAddLay1.txtItem(0).Text = item_id(Val(trvDetail.SelectedItem.Tag)).start_day
        frmAddLay1.txtItem(17).Text = item_id(Val(trvDetail.SelectedItem.Tag)).UTC_offset 'UTC offset
        If Format("1/1/1900", gDateFmt) = Format(item_id(Val(trvDetail.SelectedItem.Tag)).start_date, gDateFmt) Then
            frmAddLay1.optDate(0).Value = True
        Else
            frmAddLay1.optDate(1).Value = True
            j = 0
            
            For i = 1 To UBound(item_id)
                If item_id(i).counter = item_id(Val(trvDetail.SelectedItem.Tag)).counter Then
                    j = j + 1
                    frmAddLay1.grdDate.Rows = j + 1
                    frmAddLay1.grdDate.TextMatrix(j, 1) = Format(item_id(i).start_date, gDateFmt)
                    frmAddLay1.grdDate.TextMatrix(j, 2) = Format(item_id(i).end_date, gDateFmt)
                    frmAddLay1.grdDate.TextMatrix(j, 3) = item_id(i).dow
                End If
            Next
        End If
        frmAddLay1.txtItem(4).Text = Split(item_id(trvDetail.SelectedItem.Tag).start_time, ":")(0)
        frmAddLay1.txtItem(15).Text = Split(item_id(trvDetail.SelectedItem.Tag).start_time, ":")(1)
        frmAddLay1.txtItem(16).Text = Split(item_id(trvDetail.SelectedItem.Tag).start_time, ":")(2)
        frmAddLay1.txtItem(2).Text = item_id(Val(trvDetail.SelectedItem.Tag)).no_days
        If item_id(Val(trvDetail.SelectedItem.Tag)).contract_id = 0 Then
            If Not IsNull(item_id(Val(trvDetail.SelectedItem.Tag)).est_cost) > 0 Then
                frmAddLay1.txtItem(3).Text = item_id(Val(trvDetail.SelectedItem.Tag)).est_cost
            Else
                frmAddLay1.txtItem(3).Text = 0
            End If
        Else
            frmAddLay1.txtItem(3).Text = "From Contract"
            frmAddLay1.txtItem(3).enabled = False
        End If
        frmAddLay1.cmbType.Tag = item_id(Val(trvDetail.SelectedItem.Tag)).item_type
        If item_id(Val(trvDetail.SelectedItem.Tag)).invoice = 1 Then
            frmAddLay1.chkInv.Value = 1
        End If
        If item_id(Val(trvDetail.SelectedItem.Tag)).voucher = 0 Then
            frmAddLay1.optvch(0).Value = True
        ElseIf item_id(Val(trvDetail.SelectedItem.Tag)).voucher = 1 Then
            frmAddLay1.optvch(1).Value = True
        Else
            item_id(Val(trvDetail.SelectedItem.Tag)).voucher = 2
            frmAddLay1.optvch(2).Value = True
        End If
        If Trim(item_id(Val(trvDetail.SelectedItem.Tag)).pool_code) = "FREESALE" Then
            frmAddLay1.optAllot(0).Value = True
        ElseIf Trim(item_id(Val(trvDetail.SelectedItem.Tag)).pool_code) = "ONREQUEST" Then
            frmAddLay1.optAllot(1).Value = True
        Else
            frmAddLay1.optAllot(2).Value = True
        End If
        frmAddLay1.txtItem(6).Text = item_id(Val(trvDetail.SelectedItem.Tag)).pool_code
        If item_id(Val(trvDetail.SelectedItem.Tag)).supplier_type = 9 Then  'if air
            frmAddLay1.txtItem(1).Text = ""
            frmAddLay1.txtItem(13).Text = mId(Trim(Format(item_id(Val(trvDetail.SelectedItem.Tag)).comments)), 5)
            frmAddLay1.txtItem(10).Text = item_id(Val(trvDetail.SelectedItem.Tag)).link
            frmAddLay1.txtItem(8).Text = 0
            Call ChooseItem(frmAddLay1.cmbAirOffice, item_id(Val(trvDetail.SelectedItem.Tag)).office_id) 'kc mod 142
            txtSQL$ = "SELECT DISTINCT department_id, department FROM department, office WHERE department.office_id = " & frmAddLay1.cmbAirOffice.ItemData(frmAddLay1.cmbAirOffice.ListIndex) & " ORDER BY department"  'kc mod 142
            Call LoadBox_wText(frmAddLay1.cmbAirDept, txtSQL$, 0, "[None]")     'kc mod 142
            Call ChooseItem(frmAddLay1.cmbAirDept, item_id(Val(trvDetail.SelectedItem.Tag)).department_id) 'kc mod 142
        Else    'if not air
            frmAddLay1.txtItem(1).Text = Trim(item_id(Val(trvDetail.SelectedItem.Tag)).comments)
            frmAddLay1.txtItem(13).Text = ""
            frmAddLay1.txtItem(8).Text = Split(Format(item_id(trvDetail.SelectedItem.Tag).link, "0.000"), ".")(0)
            frmAddLay1.txtItem(18).Text = CInt(Split(Format(item_id(trvDetail.SelectedItem.Tag).link, "0.000"), ".")(1))
            frmAddLay1.txtItem(10).Text = 0
            Call ChooseItem(frmAddLay1.cmbOffice, item_id(Val(trvDetail.SelectedItem.Tag)).office_id) 'kc mod 142
            txtSQL$ = "SELECT DISTINCT department_id, department FROM department, office WHERE department.office_id = " & frmAddLay1.cmbOffice.ItemData(frmAddLay1.cmbOffice.ListIndex) & " ORDER BY department"    'kc mod 142
            Call LoadBox_wText(frmAddLay1.cmbDept, txtSQL$, 0, "[None]")    'kc mod 142
            Call ChooseItem(frmAddLay1.cmbDept, item_id(Val(trvDetail.SelectedItem.Tag)).department_id) 'kc mod 142
        End If
        If item_id(Val(trvDetail.SelectedItem.Tag)).supplier_type = 9 Or item_id(Val(trvDetail.SelectedItem.Tag)).supplier_type = 0 Then
            frmAddLay1.cmbCity.enabled = False
        End If

        frmAddLay1.txtItem(9).Text = Trim(item_id(Val(trvDetail.SelectedItem.Tag)).comments2)
        frmAddLay1.txtItem(5).Text = item_id(Val(trvDetail.SelectedItem.Tag)).non_comm
        
        If item_id(Val(trvDetail.SelectedItem.Tag)).consolidate = 1 Then
            frmAddLay1.chkConsolidate.Value = 1
        End If
        
        If item_id(Val(trvDetail.SelectedItem.Tag)).div_pax > 0 Then
            frmAddLay1.txtItem(7).Text = item_id(Val(trvDetail.SelectedItem.Tag)).div_pax
            frmAddLay1.txtItem(7).enabled = True
        End If
        
        If item_id(Val(trvDetail.SelectedItem.Tag)).extend = 2 Then
            frmAddLay1.chkEx.Value = 1
        End If
        
        frmAddLay1.cmbAir.Tag = item_id(Val(trvDetail.SelectedItem.Tag)).air_type
        frmAddLay1.txtClass.Tag = item_id(Val(trvDetail.SelectedItem.Tag)).Class
        frmAddLay1.txtFlight.Tag = item_id(Val(trvDetail.SelectedItem.Tag)).flight
        frmAddLay1.txtItem(11).Text = item_id(Val(trvDetail.SelectedItem.Tag)).link_group
        ' Save the initial value of the option group to check later incase it changes
        iInitialOptionGroup = item_id(Val(trvDetail.SelectedItem.Tag)).link_group
        frmAddLay1.txtItem(12).Text = item_id(Val(trvDetail.SelectedItem.Tag)).link_text
        frmAddLay1.txtItem(14).Text = item_id(Val(trvDetail.SelectedItem.Tag)).gst_tax
        If item_id(Val(trvDetail.SelectedItem.Tag)).supplier_type <> 0 Then
            Call ChooseText_wDash(frmAddLay1.cmbCurr, item_id(Val(trvDetail.SelectedItem.Tag)).currency_code)
        End If
        If item_id(Val(trvDetail.SelectedItem.Tag)).contract_id <= 0 And item_id(Val(trvDetail.SelectedItem.Tag)).supplier_type <> 0 Then
            frmAddLay1.cmbCurr.enabled = True
        Else
            frmAddLay1.cmbCurr.enabled = False
        End If
        frmAddLay1.chkPrice.Value = item_id(Val(trvDetail.SelectedItem.Tag)).price_build     'kc Pricing 15/10/01
        If UCase(item_id(Val(trvDetail.SelectedItem.Tag)).itin_ID) = "PICKUP" Then
            frmAddLay1.optItin(0).Value = True
            frmAddLay1.txtItin.Text = item_id(Val(trvDetail.SelectedItem.Tag)).itin_ID
        ElseIf Left(UCase(item_id(Val(trvDetail.SelectedItem.Tag)).itin_ID), 3) = "PU-" Then
            frmAddLay1.optItin(1).Value = True
            frmAddLay1.txtItin.Text = mId(item_id(Val(trvDetail.SelectedItem.Tag)).itin_ID, 4)
        Else
            frmAddLay1.optItin(2).Value = True
        frmAddLay1.txtItin.Text = item_id(Val(trvDetail.SelectedItem.Tag)).itin_ID
        End If
        
        frmAddLay1.txtItem(19).Text = Trim(Format(item_id(Val(trvDetail.SelectedItem.Tag)).address))
        If item_id(Val(trvDetail.SelectedItem.Tag)).use_pckg_comm = 1 Then
            frmAddLay1.chkPckgComm.Value = 1
        End If
        frmAddLay1.txtItem(20).Text = item_id(Val(trvDetail.SelectedItem.Tag)).layout_desc
        
        j = item_id(Val(trvDetail.SelectedItem.Tag)).counter
        
        
        ReDim orig_item_id(0)
        For X = 1 To UBound(item_id)
            If item_id(X).counter = j Then
                ReDim Preserve orig_item_id(UBound(orig_item_id) + 1)
                orig_item_id(UBound(orig_item_id)) = item_id(X)
            End If
        Next X
        
        frmAddLay1.Show vbModal
            
        If gCHANGEPACKAGE Then
            ' Check if we are a Sub Package, belong to a Package Upgrade Group and still meet the business rules
            'If Not CheckPackageInfo Then Exit Sub
                    
            txtSQL2 = ""
            For i = 1 To UBound(orig_item_id)
                'Record the package layout changes
                txtSQL2 = txtSQL2 & ";INSERT INTO dbo.package_detail_supplier_change (package_id, action_code, usr_id, creation_date " & _
                                                                                    ", contract_id, supplier_id, room_type_id, code1 " & _
                                                                                    ", supplier_type, class, flight_no, start_date, start_time, no_days, est_cost " & _
                                                                                    ", item_type, invoice, voucher, pool_code, comments, non_commission, consolidate_mul " & _
                                                                                    ", div_pax, extend_stay, air_detail, link_id, comments2, start_day, end_date " & _
                                                                                    ", link_group, link_text, gst_tax, currency_code, days_of_week, office_id, department_id " & _
                                                                                    ", UTC_offset, price_build, city_id, itinerary_id, service_address, use_pckg_comm, layout_desc)"
                txtSQL2 = txtSQL2 & " VALUES (" & grdPckg.RowData(grdPckg.row) & ", 'D', '" & FixQuote(gUSRID) & "', getdate() " & _
                                                                                    ", " & orig_item_id(i).contract_id & ", " & orig_item_id(i).supplier_id & ", " & orig_item_id(i).room_type_id & ", " & orig_item_id(i).code1 & _
                                                                                    ", " & orig_item_id(i).supplier_type & ", '" & orig_item_id(i).Class & "', " & orig_item_id(i).flight & _
                                                                                    ", '" & orig_item_id(i).start_date & "', '" & orig_item_id(i).start_time & "', " & orig_item_id(i).no_days & ", " & orig_item_id(i).est_cost & ", '" & orig_item_id(i).item_type & "', " & orig_item_id(i).invoice & ", " & orig_item_id(i).voucher & ", '" & FixQuote(orig_item_id(i).pool_code) & "'" & _
                                                                                    ", '" & FixQuote(orig_item_id(i).comments) & "', " & orig_item_id(i).non_comm & ", " & orig_item_id(i).consolidate & ", " & orig_item_id(i).div_pax & ", " & orig_item_id(i).extend & ", '" & orig_item_id(i).air_type & "', " & orig_item_id(i).link & _
                                                                                    ", '" & FixQuote(orig_item_id(i).comments2) & "', " & orig_item_id(i).start_day & ", '" & orig_item_id(i).end_date & "', " & orig_item_id(i).link_group & ", '" & FixQuote(orig_item_id(i).link_text) & "', " & orig_item_id(i).gst_tax & ", '" & orig_item_id(i).currency_code & "', '" & orig_item_id(i).dow & "'" & _
                                                                                    ", " & orig_item_id(i).office_id & ", " & orig_item_id(i).department_id & ", " & orig_item_id(i).UTC_offset & ", " & orig_item_id(i).price_build & ", " & orig_item_id(i).city_id & ", '" & FixQuote(orig_item_id(i).itin_ID) & "', '" & FixQuote(orig_item_id(i).address) & "'" & _
                                                                                    ", " & orig_item_id(i).use_pckg_comm & ", '" & FixQuote(orig_item_id(i).layout_desc) & "')"
            Next
        
            'Record the package layout changes
            If ATTEMPT(0, TRANSACTION, txtSQL2, False) < 0 Then
                Call MsgBox("Unable to modify layout item. If problem persists please contact HelpDesk.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
                    
            k = 0
            For i = 1 To UBound(item_id)
                If item_id(i).counter = j Then
                    For m = i To UBound(item_id)
                        If item_id(m).counter = j Then
                            k = k + 1
                        End If
                    Next
                    Exit For
                End If
            Next i
                    
            For j = 1 To k
                For m = i To UBound(item_id) - 1
                    item_id(m).counter = item_id(m + 1).counter
                    item_id(m).package_id = item_id(m + 1).package_id
                    item_id(m).contract_id = item_id(m + 1).contract_id
                    item_id(m).supplier_id = item_id(m + 1).supplier_id
                    item_id(m).supplier_name = item_id(m + 1).supplier_name
                    item_id(m).supplier_type = item_id(m + 1).supplier_type
                    item_id(m).room_type_id = item_id(m + 1).room_type_id
                    item_id(m).code1 = item_id(m + 1).code1
                    item_id(m).start_day = item_id(m + 1).start_day
                    item_id(m).start_date = item_id(m + 1).start_date
                    item_id(m).end_date = item_id(m + 1).end_date
                    item_id(m).start_time = item_id(m + 1).start_time
                    item_id(m).no_days = item_id(m + 1).no_days
                    item_id(m).extend = item_id(m + 1).extend
                    item_id(m).est_cost = item_id(m + 1).est_cost
                    item_id(m).item_type = item_id(m + 1).item_type
                    item_id(m).invoice = item_id(m + 1).invoice
                    item_id(m).voucher = item_id(m + 1).voucher
                    item_id(m).pool_code = item_id(m + 1).pool_code
                    item_id(m).comments = item_id(m + 1).comments
                    item_id(m).comments2 = item_id(m + 1).comments2
                    item_id(m).non_comm = item_id(m + 1).non_comm
                    item_id(m).consolidate = item_id(m + 1).consolidate
                    item_id(m).div_pax = item_id(m + 1).div_pax
                    item_id(m).air_type = item_id(m + 1).air_type
                    item_id(m).Class = item_id(m + 1).Class
                    item_id(m).flight = item_id(m + 1).flight
                    item_id(m).link = item_id(m + 1).link
                    item_id(m).link_group = item_id(m + 1).link_group
                    item_id(m).link_text = item_id(m + 1).link_text
                    item_id(m).gst_tax = item_id(m + 1).gst_tax
                    item_id(m).currency_code = item_id(m + 1).currency_code
                    item_id(m).dow = item_id(m + 1).dow
                    item_id(m).item_desc = item_id(m + 1).item_desc
                    item_id(m).city_id = item_id(m + 1).city_id
                    item_id(m).office_id = item_id(m + 1).office_id
                    item_id(m).department_id = item_id(m + 1).department_id
                    item_id(m).UTC_offset = item_id(m + 1).UTC_offset   'kc UTC
                    item_id(m).price_build = item_id(m + 1).price_build   'kc Pricing 15/10/01
                    item_id(m).itin_ID = item_id(m + 1).itin_ID
                    item_id(m).address = item_id(m + 1).address
                    item_id(m).use_pckg_comm = item_id(m + 1).use_pckg_comm
                    item_id(m).layout_desc = item_id(m + 1).layout_desc
                    item_id(m).city_name = item_id(m + 1).city_name
                    item_id(m).start_daya = item_id(m + 1).start_daya
                Next m
            Next j
            ReDim Preserve item_id(UBound(item_id) - k)
            
            'Find max item_id.counter
            k = 1
            For j = 1 To UBound(item_id)
                If item_id(j).counter > k Then
                    k = item_id(j).counter
                End If
            Next j
            k = k + 1
            
            txtSQL2 = ""
            For i = 1 To frmAddLay1.grdDate.Rows - 1
                ReDim Preserve item_id(UBound(item_id) + 1)
                item_id(UBound(item_id)).counter = k
                item_id(UBound(item_id)).package_id = 0
                item_id(UBound(item_id)).contract_id = frmAddLay1.btnOpt(0).Tag
                item_id(UBound(item_id)).supplier_id = frmAddLay1.txtSup.Tag
                item_id(UBound(item_id)).supplier_name = frmAddLay1.txtSup.Text
                item_id(UBound(item_id)).supplier_type = frmAddLay1.cmb.Tag
                If frmAddLay1.cmb.Tag = 9 Then  'if air
                    If frmAddLay1.cmbAirport(0).ListIndex > -1 Then
                        item_id(UBound(item_id)).room_type_id = frmAddLay1.cmbAirport(0).ItemData(frmAddLay1.cmbAirport(0).ListIndex)
                    Else
                        item_id(UBound(item_id)).room_type_id = 0
                    End If
                    If frmAddLay1.cmbAirport(1).ListIndex > -1 Then
                        item_id(UBound(item_id)).code1 = frmAddLay1.cmbAirport(1).ItemData(frmAddLay1.cmbAirport(1).ListIndex)
                    Else
                        item_id(UBound(item_id)).code1 = 0
                    End If
                    item_id(UBound(item_id)).comments = "CON:" & Trim(Format(frmAddLay1.txtItem(13).Text))
                    item_id(UBound(item_id)).air_type = Trim(frmAddLay1.cmbAir.Tag)
                    item_id(UBound(item_id)).Class = Trim(Format(frmAddLay1.txtClass.Text))
                    item_id(UBound(item_id)).flight = Trim(Format(frmAddLay1.txtFlight.Text))
                    If frmAddLay1.txtItem(10).Text = "" Then
                        item_id(UBound(item_id)).link = 0
                    Else
                        item_id(UBound(item_id)).link = frmAddLay1.txtItem(10).Text
                    End If
                    item_id(UBound(item_id)).link_group = 0
                    item_id(UBound(item_id)).link_text = ""
                    item_id(UBound(item_id)).office_id = frmAddLay1.cmbAirOffice.ItemData(frmAddLay1.cmbAirOffice.ListIndex)  'kc mod 142
                    item_id(UBound(item_id)).department_id = frmAddLay1.cmbAirDept.ItemData(frmAddLay1.cmbAirDept.ListIndex)  'kc mod 142
                Else    'if not air
                    If frmAddLay1.cmb1.enabled = True And frmAddLay1.cmb1.ListIndex > -1 Then
                        item_id(UBound(item_id)).room_type_id = frmAddLay1.cmb1.ItemData(frmAddLay1.cmb1.ListIndex)
                    Else
                        item_id(UBound(item_id)).room_type_id = 0
                    End If
                    If frmAddLay1.cmb2.enabled = True And frmAddLay1.cmb2.ListIndex > -1 Then
                        item_id(UBound(item_id)).code1 = frmAddLay1.cmb2.ItemData(frmAddLay1.cmb2.ListIndex)
                    Else
                        item_id(UBound(item_id)).code1 = 0
                    End If
                    item_id(UBound(item_id)).comments = Trim(frmAddLay1.txtItem(1).Text)
                    item_id(UBound(item_id)).air_type = "R"
                    item_id(UBound(item_id)).Class = 0
                    item_id(UBound(item_id)).flight = 0
                    If frmAddLay1.txtItem(8).Text = "" Then
                        item_id(UBound(item_id)).link = 0
                    Else
                        item_id(UBound(item_id)).link = CInt(frmAddLay1.txtItem(8).Text) + (CInt(frmAddLay1.txtItem(18).Text) / 1000)
                    End If
                    item_id(UBound(item_id)).link_group = frmAddLay1.txtItem(11).Text
                    item_id(UBound(item_id)).link_text = frmAddLay1.txtItem(12).Text
                    item_id(UBound(item_id)).office_id = frmAddLay1.cmbOffice.ItemData(frmAddLay1.cmbOffice.ListIndex)  'kc mod 142
                    item_id(UBound(item_id)).department_id = frmAddLay1.cmbDept.ItemData(frmAddLay1.cmbDept.ListIndex)  'kc mod 142
                End If
                item_id(UBound(item_id)).start_day = Val(frmAddLay1.txtItem(0).Text)
                item_id(UBound(item_id)).UTC_offset = frmAddLay1.txtItem(17).Text   'kc UTC
                If Len(Trim(frmAddLay1.grdDate.TextMatrix(1, 1))) > 0 Then
                    item_id(UBound(item_id)).start_date = frmAddLay1.grdDate.TextMatrix(i, 1)
                    item_id(UBound(item_id)).end_date = frmAddLay1.grdDate.TextMatrix(i, 2)
                    item_id(UBound(item_id)).dow = frmAddLay1.grdDate.TextMatrix(i, 3)
                Else
                    item_id(UBound(item_id)).start_date = Format("1/1/1900", gDateFmt)
                    item_id(UBound(item_id)).end_date = Format("1/1/1900", gDateFmt)
                    item_id(UBound(item_id)).dow = "SMTWQFJ"
                End If
                
                item_id(UBound(item_id)).start_time = Format(Trim(frmAddLay1.txtItem(4).Text), "00") & ":" & Format(Trim(frmAddLay1.txtItem(15).Text), "00") & ":" & Format(Trim(frmAddLay1.txtItem(16).Text), "00")
                item_id(UBound(item_id)).no_days = Val(frmAddLay1.txtItem(2).Text)
                If frmAddLay1.txtItem(3).enabled = True Then
                    item_id(UBound(item_id)).est_cost = frmAddLay1.txtItem(3).Text
                Else
                    item_id(UBound(item_id)).est_cost = 0
                End If
                
                item_id(UBound(item_id)).item_type = frmAddLay1.cmbType.Tag
                item_id(UBound(item_id)).invoice = frmAddLay1.chkInv.Value
                If frmAddLay1.optvch(0).Value = True Then
                    item_id(UBound(item_id)).voucher = 0
                ElseIf frmAddLay1.optvch(1).Value = True Then
                    item_id(UBound(item_id)).voucher = 1
                Else
                    item_id(UBound(item_id)).voucher = 2
                End If
                item_id(UBound(item_id)).pool_code = frmAddLay1.txtItem(6).Text
                item_id(UBound(item_id)).comments2 = Trim(frmAddLay1.txtItem(9).Text)
                item_id(UBound(item_id)).non_comm = Val(frmAddLay1.txtItem(5).Text)
                item_id(UBound(item_id)).consolidate = frmAddLay1.chkConsolidate.Value
                item_id(UBound(item_id)).div_pax = Val(frmAddLay1.txtItem(7).Text)
                item_id(UBound(item_id)).extend = 0
                
                If frmAddLay1.chkEx.Value = 1 Then
                    item_id(UBound(item_id)).extend = 2
                End If
                
                item_id(UBound(item_id)).gst_tax = Val(frmAddLay1.txtItem(14).Text)
                If frmAddLay1.cmb.ItemData(frmAddLay1.cmb.ListIndex) <> 0 Then
                    item_id(UBound(item_id)).currency_code = Left(Trim(frmAddLay1.cmbCurr.Text), 3)
                Else
                    item_id(UBound(item_id)).currency_code = ""
                End If
                If frmAddLay1.cmbCity.enabled = False Then
                    item_id(UBound(item_id)).city_id = 0
                Else
                    item_id(UBound(item_id)).city_id = frmAddLay1.cmbCity.ItemData(frmAddLay1.cmbCity.ListIndex)
                End If
                item_id(UBound(item_id)).price_build = frmAddLay1.chkPrice.Value    'kc Pricing 15/10/01
                If frmAddLay1.optItin(1).Value = True Then
                    item_id(UBound(item_id)).itin_ID = "PU-" & Trim(frmAddLay1.txtItin.Text)
                Else
                item_id(UBound(item_id)).itin_ID = frmAddLay1.txtItin.Text
                End If
                item_id(UBound(item_id)).address = Trim(Format(frmAddLay1.txtItem(19).Text))
                item_id(UBound(item_id)).use_pckg_comm = frmAddLay1.chkPckgComm.Value
                item_id(UBound(item_id)).layout_desc = Trim(Format(frmAddLay1.txtItem(20).Text))
                Select Case item_id(UBound(item_id)).supplier_type
                Case 0:
                    txtSQL$ = "SELECT pckg_description FROM package_header WHERE package_id = " & item_id(UBound(item_id)).contract_id
                    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                        item_id(UBound(item_id)).item_desc = "Package: " & RECSET(0)("pckg_description") & " (" & item_id(UBound(item_id)).item_type & ")"
                    End If
                    
                Case 1, 8, 10, 12:
                    txtSQL$ = "SELECT lookup.description, name FROM lookup, supplier WHERE supplier_id = " & item_id(UBound(item_id)).supplier_id & " AND type = 'CONTRACT TYPE' AND id = " & item_id(UBound(item_id)).supplier_type
                    If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
                        item_id(UBound(item_id)).item_desc = RECSET(0)("description") & ": " & RECSET(0)("name") & " (" & item_id(UBound(item_id)).item_type & ")"
                    End If
                    
                Case Else:
                    If item_id(UBound(item_id)).contract_id > 0 Then
                        txtSQL$ = "SELECT lookup.description, contract.description AS name FROM contract, lookup WHERE contract_id = " & item_id(UBound(item_id)).contract_id & "  AND type = 'CONTRACT TYPE' AND id = " & item_id(UBound(item_id)).supplier_type
                        If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
                            item_id(UBound(item_id)).item_desc = RECSET(0)("description") & ": " & RECSET(0)("name") & " (" & item_id(UBound(item_id)).item_type & ")"
                        End If
                    Else
                        txtSQL$ = "SELECT lookup.description, name FROM lookup, supplier WHERE supplier_id = " & item_id(UBound(item_id)).supplier_id & " AND type = 'CONTRACT TYPE' AND id = " & item_id(UBound(item_id)).supplier_type
                        If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
                            item_id(UBound(item_id)).item_desc = RECSET(0)("description") & ": " & RECSET(0)("name") & " (" & item_id(UBound(item_id)).item_type & ") " & item_id(UBound(item_id)).comments
                        End If
                    End If
                End Select
                RECSET(0).Close
                
                'Record the package layout changes
                txtSQL2 = txtSQL2 & ";INSERT INTO dbo.package_detail_supplier_change (package_id, action_code, usr_id, creation_date " & _
                                                                                    ", contract_id, supplier_id, room_type_id, code1 " & _
                                                                                    ", supplier_type, class, flight_no, start_date, start_time, no_days, est_cost " & _
                                                                                    ", item_type, invoice, voucher, pool_code, comments, non_commission, consolidate_mul " & _
                                                                                    ", div_pax, extend_stay, air_detail, link_id, comments2, start_day, end_date " & _
                                                                                    ", link_group, link_text, gst_tax, currency_code, days_of_week, office_id, department_id " & _
                                                                                    ", UTC_offset, price_build, city_id, itinerary_id, service_address, use_pckg_comm, layout_desc)"
                txtSQL2 = txtSQL2 & " VALUES (" & grdPckg.RowData(grdPckg.row) & ", 'I', '" & FixQuote(gUSRID) & "', getdate() " & _
                                                                                    ", " & item_id(UBound(item_id)).contract_id & ", " & item_id(UBound(item_id)).supplier_id & ", " & item_id(UBound(item_id)).room_type_id & ", " & item_id(UBound(item_id)).code1 & _
                                                                                    ", " & item_id(UBound(item_id)).supplier_type & ", '" & item_id(UBound(item_id)).Class & "', " & item_id(UBound(item_id)).flight & _
                                                                                    ", '" & item_id(UBound(item_id)).start_date & "', '" & item_id(UBound(item_id)).start_time & "', " & item_id(UBound(item_id)).no_days & ", " & item_id(UBound(item_id)).est_cost & ", '" & item_id(UBound(item_id)).item_type & "', " & item_id(UBound(item_id)).invoice & ", " & item_id(UBound(item_id)).voucher & ", '" & FixQuote(item_id(UBound(item_id)).pool_code) & "'" & _
                                                                                    ", '" & FixQuote(item_id(UBound(item_id)).comments) & "', " & item_id(UBound(item_id)).non_comm & ", " & item_id(UBound(item_id)).consolidate & ", " & item_id(UBound(item_id)).div_pax & ", " & item_id(UBound(item_id)).extend & ", '" & item_id(UBound(item_id)).air_type & "', " & item_id(UBound(item_id)).link & _
                                                                                    ", '" & FixQuote(item_id(UBound(item_id)).comments2) & "', " & item_id(UBound(item_id)).start_day & ", '" & item_id(UBound(item_id)).end_date & "', " & item_id(UBound(item_id)).link_group & ", '" & FixQuote(item_id(UBound(item_id)).link_text) & "', " & item_id(UBound(item_id)).gst_tax & ", '" & item_id(UBound(item_id)).currency_code & "', '" & item_id(UBound(item_id)).dow & "'" & _
                                                                                    ", " & item_id(UBound(item_id)).office_id & ", " & item_id(UBound(item_id)).department_id & ", " & item_id(UBound(item_id)).UTC_offset & ", " & item_id(UBound(item_id)).price_build & ", " & item_id(UBound(item_id)).city_id & ", '" & FixQuote(item_id(UBound(item_id)).itin_ID) & "', '" & FixQuote(item_id(UBound(item_id)).address) & "'" & _
                                                                                    ", " & item_id(UBound(item_id)).use_pckg_comm & ", '')"
            Next
            Unload frmAddLay1
            Set frmAddLay1 = Nothing
            
            'Record the package layout changes
            If ATTEMPT(0, TRANSACTION, txtSQL2, False) < 0 Then
                Call MsgBox("Unable to modify layout item. If problem persists please contact HelpDesk.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            
            
            Call LoadLayout
            
            If prvModify Then
                cmdMain(1).enabled = True
                cmdMain(2).enabled = True
            End If
            For i = 0 To 6
                If i <> 3 And i <> 1 Then
                    mnu(i).enabled = False
                End If
            Next
            grdPckg.enabled = False
            daymnu(4).enabled = True
            daymnu(5).enabled = True
        End If
    Case 4:     'Save Layout
' APP-392 - Packages - Show Grp no. in colour and do not allow duplications on saving (OPT#1) KT  27/8/14
' Moved code that displays warning to after update since the data is still valid (see below)
'        txtSQL$ = "SELECT status1 FROM dbo.package_header WHERE package_id = " & grdPckg.RowData(grdPckg.row)
'        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
'            If RECSET(0)("status1") = "S" Or RECSET(0)("status1") = "I" Then
'                Call MsgBox("Package is On Sale.  Package can not be modified.", vbExclamation, GetAppTitle)
'                Exit Sub
'            End If
'        End If
'
'        Call ValidateGroupNumbers(grdPckg.RowData(grdPckg.row), sError)
'        If sError <> "" Then
'            Call MsgBox(sError, vbExclamation, GetAppTitle)
'        End If
                     
        gDB.BeginTrans
        
        ' Update the Package Header record if the Package Upgrade Group has changed
            If bClearPackageUpgradeGroup = True Then
                txtSQL$ = "UPDATE dbo.package_header Set Opt_Group_ID = " & iNewPackageUpgradeGroup & " WHERE package_id = " & grdPckg.RowData(grdPckg.row)
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
                ' Update the grid with the new Package Upgrade Group
                iCurrentUpgradeOptionGroup = iNewPackageUpgradeGroup
                If iNewPackageUpgradeGroup = 0 Then
                    grdPckg.TextMatrix(grdPckg.row, 20) = ""
                    sCurrentPackageUpgradeGroup = ""
                Else
                    sCurrentPackageUpgradeGroup = "(G" & Trim$(CStr(iNewPackageUpgradeGroup)) & ")"
                    grdPckg.TextMatrix(grdPckg.row, 20) = "G" & Trim$(CStr(iNewPackageUpgradeGroup))
                End If
            End If
        
            txtSQL$ = "DELETE FROM dbo.package_detail_supplier WHERE package_id = " & grdPckg.RowData(grdPckg.row)
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
             
            'Changed for speed optimisation
            txtSQL$ = ""
            For i = 1 To UBound(item_id)
                If i = 1 Then
                    txtSQL$ = ""
                Else
                    txtSQL$ = txtSQL$ & "; "
                End If
                txtSQL$ = txtSQL$ & "INSERT INTO dbo.package_detail_supplier (package_id, contract_id, supplier_id, room_type_id, code1, class, flight_no, start_day, start_date, end_date, start_time, no_days, supplier_type, est_cost, item_type, invoice, voucher, pool_code, comments, non_commission, consolidate_mul, div_pax, extend_stay, air_detail, link_id, comments2, link_group, link_text, gst_tax, currency_code, days_of_week, city_id, office_id, department_id, UTC_offset, price_build,itinerary_id,service_address, use_pckg_comm)"
                txtSQL$ = txtSQL$ & " VALUES (" & grdPckg.RowData(grdPckg.row) & ", " & item_id(i).contract_id & ", " & item_id(i).supplier_id & ", " & item_id(i).room_type_id & ", " & item_id(i).code1 & ", '" & item_id(i).Class & "', '" & item_id(i).flight & "', " & item_id(i).start_day & ", '" & Format(item_id(i).start_date, gDateFmt) & "', '" & Format(item_id(i).end_date, gDateFmt) & "', '" & item_id(i).start_time & "', " & item_id(i).no_days & ", " & item_id(i).supplier_type & " ," & item_id(i).est_cost & ", '" & item_id(i).item_type & "', " & item_id(i).invoice & ", " & item_id(i).voucher & ", '" & item_id(i).pool_code & "', '" & FixQuote(Trim(item_id(i).comments)) & "', " & item_id(i).non_comm & ", " & item_id(i).consolidate & ", " & item_id(i).div_pax & ", " & item_id(i).extend & ", '" & item_id(i).air_type & "', " & item_id(i).link & ", '" & FixQuote(Trim(item_id(i).comments2)) & "', " & item_id(i).link_group & ", '" & FixQuote(item_id(i).link_text) & "', " & item_id(i).gst_tax & ","
                txtSQL$ = txtSQL$ & "'" & item_id(i).currency_code & "', '" & item_id(i).dow & "', " & item_id(i).city_id & ", " & item_id(i).office_id & "," & item_id(i).department_id & "," & item_id(i).UTC_offset & "," & item_id(i).price_build & " , '" & item_id(i).itin_ID & "', '" & FixQuote(item_id(i).address) & "', " & item_id(i).use_pckg_comm & ")"
            Next i
            If txtSQL$ <> "" Then
                txtSQL$ = txtSQL$ & "; exec dbo.usp_update_pckg_layout_desc " & grdPckg.RowData(grdPckg.row)
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
            End If
                          
            ' Double check the Package Upgrade Option is still valid, if not remode the PUG from the header record
            If Not ValidateEntirePackage(grdPckg.RowData(grdPckg.row)) Then
                txtSQL$ = "UPDATE dbo.package_header Set Opt_Group_ID = 0 WHERE package_id = " & grdPckg.RowData(grdPckg.row)
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
                grdPckg.TextMatrix(grdPckg.row, 20) = ""
                If iCurrentUpgradeOptionGroup <> 0 Then
                    MsgBox "Package Upgrade Group is invalid, it has been removed from the package header", vbOKOnly, GetAppTitle
                End If
            End If
            
            gDB.CommitTrans
            
            ' APP-392 - Display a warning if duplicate Option numbers KT  27/8/14
            txtSQL$ = "SELECT status1 FROM dbo.package_header WHERE package_id = " & grdPckg.RowData(grdPckg.row)
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                If RECSET(0)("status1") = "S" Or RECSET(0)("status1") = "I" Then
                    Call MsgBox("Package is On Sale.  Package can not be modified.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
            End If
                    
            Call ValidateGroupNumbers(grdPckg.RowData(grdPckg.row), sError)
            If sError <> "" Then
                Call MsgBox(sError, vbExclamation, GetAppTitle)
            End If
        
        
            Call MsgBox("Package/Tour has been successfully Saved.", vbExclamation, GetAppTitle)
            
            'Mass Update not applicable for Sub-Packages
            If grdPckg.TextMatrix(grdPckg.row, 9) <> 1 And CInt(tourStatus) <> 2 Then
                If MsgBox("Would you like to update related tours/variations?", vbYesNo, GetAppTitle) = vbYes Then
                    load frmPckgsUpdate
                    frmPckgsUpdate.Tag = grdPckg.RowData(grdPckg.row)
                    frmPckgsUpdate.txtModType.Text = "Package Layout"
                    frmPckgsUpdate.Show vbModal
                End If
            End If
                    
            cmdMain(1).enabled = False
            cmdMain(2).enabled = False
            For i = 0 To 6
                If i <> 3 And i <> 1 Then
                    mnu(i).enabled = True
                End If
            Next
            mnu(4).enabled = prvModify
            grdPckg.enabled = True
            daymnu(4).enabled = False
            daymnu(5).enabled = False
            
            Call grdPckg_Click ' J9 wants this removed, side affect is the Package Upgrade Group will not display in blue until the user selects the package again
        
    Case 5:     'DO NOT Save Layout

        If MsgBox("Are you sure you wish to discard any changes?", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If

        cmdMain(1).enabled = False
        cmdMain(2).enabled = False
        For i = 0 To 6
            If i <> 3 And i <> 1 Then
                mnu(i).enabled = True
            End If
        Next
        mnu(4).enabled = prvModify
        grdPckg.enabled = True
        daymnu(4).enabled = False
        daymnu(5).enabled = False

        Call grdPckg_Click
    Case 7:     'Import Layout Items
        With cib
            .BoxCaption = "Package #"
            .BoxPromptText = "Enter the Package Number to Import."
            .BoxDataType = ibxLongInteger
            .InputBoxValue "", pckg_id, mr
        End With
        If mr = vbCancel Or pckg_id <= 0 Then Exit Sub
        pre = False
        post = False
        txtSQL$ = "SELECT no_days, Opt_group_ID FROM dbo.package_header WHERE package_id = " & pckg_id
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            With cib
                .Initialise
                .BoxCaption = "Begin Day (Import)"
                .BoxPromptText = "Enter the First Day you want to Import from Package # " & pckg_id & "."
                .BoxDataType = ibxInteger
                .InputBoxValue 1, bday, mr
            End With
            If mr = vbCancel Or bday <= 0 Then Exit Sub
            With cib
                .Initialise
                .BoxCaption = "End Day (Import)"
                .BoxPromptText = "Enter the Last Day you want to Import from Package # " & pckg_id & "."
                .BoxDataType = ibxInteger
                .InputBoxValue RECSET(0)("no_days"), eday, mr
            End With
            If mr = vbCancel Or eday <= 0 Then Exit Sub
            
            With cib
                .Initialise
                .BoxCaption = "Start Day"
                .BoxPromptText = "Enter the Start Day of these item(s) for Package # " & grdPckg.RowData(grdPckg.row) & "."
                .BoxDataType = ibxInteger
                .InputBoxValue 1, sDay, mr
            End With
            If mr = vbCancel Or sDay <= 0 Then Exit Sub
            
            If (eday - bday) + sDay > Val(Trim(grdPckg.TextMatrix(grdPckg.row, 5))) Then
                Call MsgBox("Days Out of Range.  Please Increase the # Days for Package # " & grdPckg.RowData(grdPckg.row) & ".", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            txtSQL$ = "SELECT DISTINCT start_day FROM package_detail_supplier WHERE package_id = " & pckg_id & " AND start_day in (0, 99)"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                Do Until RECSET(0).EOF
                    If RECSET(0)("start_day") = 0 Then
                        pre = True
                    End If
                    If RECSET(0)("start_day") = 99 Then
                        post = True
                    End If
                    RECSET(0).MoveNext
                Loop
                If pre = True Then
                    If MsgBox("Would you like to import the Pre-Accomodations?", vbYesNo, GetAppTitle) = vbNo Then
                        pre = False
                    End If
                End If
                If post = True Then
                    If MsgBox("Would you like to import the Post-Accomodations?", vbYesNo, GetAppTitle) = vbNo Then
                        post = False
                    End If
                End If
            End If
        Else
            Call MsgBox("Package Does Not Exist.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
             
        If Val(grdPckg.TextMatrix(grdPckg.row, 9)) = 1 Then
            txtSQL$ = "SELECT udf_package_detail_supplier_view.*, isnull(supplier.name, '') as supplier_name FROM udf_package_detail_supplier_view(" & pckg_id & ") LEFT JOIN supplier ON udf_package_detail_supplier_view.supplier_id = supplier.supplier_id WHERE sub_package_id = 0 AND supplier_type > 0 AND ((start_day >= " & bday & " AND start_day + no_days - 1 <= " & eday & ")"
        Else
            txtSQL$ = "SELECT udf_package_detail_supplier_view.*, isnull(supplier.name, '') as supplier_name FROM udf_package_detail_supplier_view(" & pckg_id & ") LEFT JOIN supplier ON udf_package_detail_supplier_view.supplier_id = supplier.supplier_id WHERE sub_package_id = 0 AND ((start_day >= " & bday & " AND start_day + no_days - 1 <= " & eday & ")"
        End If
        If pre = True Then
            txtSQL$ = txtSQL$ & " OR start_day = 0"
        End If
        If post = True Then
            txtSQL$ = txtSQL$ & " OR start_day = 99"
        End If
        txtSQL$ = txtSQL$ & ")"
        rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
        If rcds& > 0 Then
            j = UBound(item_id)
            If UBound(item_id) < 1 Then
                ReDim item_id(rcds&)
            Else
                ReDim Preserve item_id(UBound(item_id) + rcds&)
            End If
            
            cnt = item_id(j).counter
            Do Until RECSET(0).EOF
                If item_id(j).contract_id <> RECSET(0)("contract_id") Or item_id(j).supplier_id <> RECSET(0)("supplier_id") Or item_id(j).supplier_type <> RECSET(0)("supplier_type") Or item_id(j).room_type_id <> RECSET(0)("room_type_id") Or item_id(j).code1 <> RECSET(0)("code1") Or item_id(j).start_day <> RECSET(0)("start_day") Or item_id(j).start_time <> RECSET(0)("start_time") Then
                    cnt = cnt + 1
                End If
                j = j + 1
                item_id(j).counter = cnt
                item_id(j).package_id = 0
                item_id(j).contract_id = RECSET(0)("contract_id")
                item_id(j).supplier_id = RECSET(0)("supplier_id")
                item_id(j).supplier_name = RECSET(0)("supplier_name")
                item_id(j).supplier_type = RECSET(0)("supplier_type")
                item_id(j).room_type_id = RECSET(0)("room_type_id")
                item_id(j).code1 = RECSET(0)("code1")
                If RECSET(0)("start_day") = 0 Then
                    item_id(j).start_day = 0
                ElseIf RECSET(0)("start_day") = 99 Then
                    item_id(j).start_day = 99
                Else
                item_id(j).start_day = RECSET(0)("start_day") + (sDay - bday)
                End If
                item_id(j).start_date = RECSET(0)("start_date")
                item_id(j).end_date = RECSET(0)("end_date")
                item_id(j).start_time = RECSET(0)("start_time")
                item_id(j).no_days = RECSET(0)("no_days")
                item_id(j).est_cost = RECSET(0)("est_cost")
                item_id(j).item_type = RECSET(0)("item_type")
                item_id(j).invoice = RECSET(0)("invoice")
                item_id(j).voucher = RECSET(0)("voucher")
                item_id(j).pool_code = RECSET(0)("pool_code")
                item_id(j).comments = Trim(RECSET(0)("comments"))
                item_id(j).comments2 = Trim(RECSET(0)("comments2"))
                item_id(j).non_comm = RECSET(0)("non_commission")
                item_id(j).consolidate = RECSET(0)("consolidate_mul")
                item_id(j).div_pax = RECSET(0)("div_pax")
                item_id(j).extend = RECSET(0)("extend_stay")
                item_id(j).air_type = RECSET(0)("air_detail")
                item_id(j).Class = RECSET(0)("class")
                item_id(j).flight = RECSET(0)("flight_no")
                item_id(j).link = RECSET(0)("link_id")
                item_id(j).link_group = RECSET(0)("link_group")
                item_id(j).link_text = RECSET(0)("link_text")
                item_id(j).gst_tax = RECSET(0)("gst_tax")
                item_id(j).currency_code = RECSET(0)("currency_code")
                item_id(j).dow = RECSET(0)("days_of_week")
                item_id(j).item_desc = RECSET(0)("item_desc")
                item_id(j).city_id = RECSET(0)("city_id")
                item_id(j).office_id = RECSET(0)("office_id")
                item_id(j).department_id = RECSET(0)("department_id")
                item_id(j).UTC_offset = RECSET(0)("UTC_offset")
                item_id(j).price_build = RECSET(0)("price_build")   'kc Pricing 15/10/01
                item_id(j).itin_ID = RECSET(0)("itinerary_id")
                item_id(j).address = Trim(Format(RECSET(0)("service_address")))
                item_id(j).use_pckg_comm = RECSET(0)("use_pckg_comm")
                item_id(j).layout_desc = RECSET(0)("layout_desc")
                item_id(j).start_daya = RECSET(0)("start_daya")
                RECSET(0).MoveNext
            Loop
        End If

    txtSQL$ = "EXEC usp_get_package_subpackage_items " & pckg_id
    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
    If rcds& > 0 Then
        k = 0
        Do Until RECSET(0).EOF
            If k = 0 Or item_id(i).contract_id <> RECSET(0)("contract_id") Or item_id(i).supplier_id <> RECSET(0)("supplier_id") Or item_id(i).supplier_type <> RECSET(0)("supplier_type") Or item_id(i).room_type_id <> RECSET(0)("room_type_id") Or item_id(i).code1 <> RECSET(0)("code1") Or item_id(i).start_day <> RECSET(0)("start_day") Or item_id(i).start_time <> RECSET(0)("start_time") Then
                j = j + 1
            End If
            k = k + 1
            ReDim Preserve sub_id(UBound(sub_id) + 1)
            sub_id(k).counter = j
            sub_id(k).package_id = RECSET(0)("sub_package_id")
            sub_id(k).contract_id = RECSET(0)("contract_id")
            sub_id(k).supplier_id = RECSET(0)("supplier_id")
            sub_id(k).supplier_name = RECSET(0)("supplier_name")
            sub_id(k).supplier_type = RECSET(0)("supplier_type")
            sub_id(k).room_type_id = RECSET(0)("room_type_id")
            sub_id(k).code1 = RECSET(0)("code1")
            sub_id(k).start_day = RECSET(0)("start_day")
            sub_id(k).start_date = RECSET(0)("start_date")
            sub_id(k).end_date = RECSET(0)("end_date")
            sub_id(k).start_time = RECSET(0)("start_time")
            sub_id(k).no_days = RECSET(0)("no_days")
            sub_id(k).extend = RECSET(0)("extend_stay")
            sub_id(k).est_cost = RECSET(0)("est_cost")
            sub_id(k).item_type = RECSET(0)("item_type")
            sub_id(k).invoice = RECSET(0)("invoice")
            sub_id(k).voucher = RECSET(0)("voucher")
            sub_id(k).pool_code = RECSET(0)("pool_code")
            sub_id(k).comments = RECSET(0)("comments")
            sub_id(k).comments2 = RECSET(0)("comments2")
            sub_id(k).non_comm = RECSET(0)("non_commission")
            sub_id(k).consolidate = RECSET(0)("consolidate_mul")
            sub_id(k).div_pax = RECSET(0)("div_pax")
            sub_id(k).air_type = Format(RECSET(0)("air_detail"))
            sub_id(k).Class = Format(RECSET(0)("class"))
            sub_id(k).flight = RECSET(0)("flight_no")
            sub_id(k).link = Val(Format(RECSET(0)("sub_link_id")))
            sub_id(k).link_group = RECSET(0)("link_group")
            sub_id(k).link_text = RECSET(0)("link_text")
            sub_id(k).gst_tax = RECSET(0)("gst_tax")
            sub_id(k).currency_code = RECSET(0)("currency_code")
            sub_id(k).dow = RECSET(0)("days_of_week")
            sub_id(k).item_desc = Trim(RECSET(0)("item_desc"))
            sub_id(k).city_id = Trim(RECSET(0)("city_id"))
            sub_id(k).office_id = Trim(RECSET(0)("office_id"))  'kc mod 142
            sub_id(k).department_id = Trim(RECSET(0)("department_id"))  'kc mod 142
            sub_id(k).UTC_offset = Trim(RECSET(0)("UTC_offset"))  'kc UTC
            sub_id(k).price_build = Trim(RECSET(0)("price_build"))  'kc pricing 15/10/01
            sub_id(k).itin_ID = Trim(RECSET(0)("itinerary_id"))
            sub_id(k).address = Format(RECSET(0)("service_address"))
            sub_id(k).use_pckg_comm = RECSET(0)("use_pckg_comm")
            sub_id(k).layout_desc = NullToS(RECSET(0)("layout_desc"))
            sub_id(k).city_name = RECSET(0)("city_name")
            sub_id(k).start_daya = RECSET(0)("start_daya")
            RECSET(0).MoveNext
        Loop
    End If
     
        'kc 19/7/01 Update departure dates
        If MsgBox("Would you like to include the departure dates in the import?", vbYesNo, GetAppTitle) = vbYes Then
        'check for existing departure dates before copying new departure dates across
            txtSQL$ = "SELECT * from package_price where package_id = " & grdPckg.RowData(grdPckg.row)
            rcds& = 0
            change = True
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                rcds& = RECSET(0).RecordCount
            End If
            If rcds& > 0 Then
                If MsgBox("Departure dates already exist.  These will be replaced by the new departure dates.  Do you wish to proceed?", vbYesNo, GetAppTitle) = vbNo Then change = False
            End If
            If change = True Then
            'delete existing departure dates, need a commit rollback here
                gDB.BeginTrans
                txtSQL$ = "DELETE package_price WHERE package_id = " & grdPckg.RowData(grdPckg.row)
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                Else
                     txtSQL$ = "INSERT INTO package_price (package_id, start_date, end_date, price_config_id, pax_type, guest_config_id, sale_curr, days_of_week, season) select " & grdPckg.RowData(grdPckg.row) & ", DateAdd(d, -(" & sDay - bday & "), start_date),DateAdd(d, -(" & sDay - bday & "),end_date), price_config_id, pax_type, guest_config_id, sale_curr, days_of_week, season FROM package_price WHERE package_id = " & pckg_id & " AND price_config_id = 0"  'kc MOD 169 add season
                     If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                         gDB.RollbackTrans
                     Else
                         gDB.CommitTrans
                     End If
                End If
            End If
        End If
        
        'Update itineraries
        If MsgBox("Would you like to include the itinerary items in the import?", vbYesNo, GetAppTitle) = vbYes Then
            txtSQL$ = "INSERT INTO package_detail (package_id, detail_day, itinerary_id, start_date, end_date, days_of_week, link_group, itinerary_time) SELECT " & grdPckg.RowData(grdPckg.row) & ", detail_day + (" & sDay - bday & "), itinerary_id, start_date, end_date, days_of_week, link_group, itinerary_time FROM package_detail WHERE package_id = " & pckg_id & " AND detail_day BETWEEN " & bday & " AND " & eday
            Call ATTEMPT(0, TRANSACTION, txtSQL$, True)
        End If
        
        'Update Change of Itinerary
        If MsgBox("Would you like to copy the Change of Itinerary information into the new package?", vbYesNo, GetAppTitle) = vbYes Then
            txtSQL$ = "SELECT DISTINCT package_id FROM package_price WHERE package_id = " & grdPckg.RowData(grdPckg.row)
            If ATTEMPT(0, QUERY, txtSQL$, True) <= 0 Then
                Call MsgBox("Cannot copy Change of Itinerary until departure dates created.", vbOKOnly, GetAppTitle)
            Else
                txtSQL$ = "INSERT INTO package_detail_change (package_id, package_detail_change.start_date, package_detail_change.end_date, day, itin_change) SELECT " & grdPckg.RowData(grdPckg.row) & ", dateadd(d, -(" & sDay - bday & "),package_detail_change.start_date), package_detail_change.end_date, day + " & sDay - bday & ", itin_change FROM package_detail_change, package_header, package_price as new, package_price as old  "
                txtSQL$ = txtSQL$ & "WHERE package_detail_change.package_id = " & pckg_id & " AND day >= " & bday & " AND day  < = " & eday & " and day + " & sDay - bday & " <= no_days AND package_header.package_id = " & grdPckg.RowData(grdPckg.row) & " AND new.package_id = " & grdPckg.RowData(grdPckg.row) & " AND old.package_id = " & pckg_id & " And new.price_config_id = 0 and old.price_config_id = 0 "
                txtSQL$ = txtSQL$ & "AND  new.start_date = dateadd(d, - " & sDay - bday & " , old.start_date) AND old.start_date = package_detail_change.start_date"
                Call ATTEMPT(0, TRANSACTION, txtSQL$, True)
            End If
        End If
        
        If prvModify Then
            cmdMain(1).enabled = True
            cmdMain(2).enabled = True
        End If
        
        For i = 0 To 6
            If i <> 3 And i <> 1 Then
                mnu(i).enabled = False
            End If
        Next
        grdPckg.enabled = False
        daymnu(4).enabled = True
        daymnu(5).enabled = True
        Call LoadDepartures 'kc MOD TP 23/7/01 populate dep box
        Call LoadLayout

    End Select
    
End Sub
Private Sub flemnu_Click(Index As Integer)
Dim i As Integer
Dim rcom$
Dim txtSQL$
Dim cib     As New clsInputBox
Dim m       As VbMsgBoxResult

    Select Case Index
    Case 0:   ' open
        With cib
            .BoxCaption = "Open Package"
            .BoxPromptText = "Enter Package Number:"
            .BoxDataType = ibxLongInteger
            .InputBoxValue "", rcom$, m
        End With
        If m <> vbCancel Then
            If Val(rcom$) > 0 Then
                saveFindTxt = "package_id = " & rcom$
                Call LoadPackage(saveFindTxt)
                rptmnu(2).enabled = True
                mnu(5).enabled = True
                cmdDynamicPricing.enabled = (grdPckg.RowData(grdPckg.row) > 0)
            Else
                Call MsgBox("Not a valid Package Number.  Package Numbers must be numeric.", vbExclamation, GetAppTitle)
            End If
        End If
    Case 2:   'find
        load frmSearch1
        frmSearch1.Tag = "P"
        frmSearch1.Show vbModal
            
        If Len(frmSearch1.Tag) > 1 And Right(frmSearch1.Tag, 3) <> "'%'" Then
            saveFindTxt$ = frmSearch1.Tag
            Call LoadPackage(saveFindTxt)
            mnu(5).enabled = True
            rptmnu(2).enabled = True
            cmdDynamicPricing.enabled = (grdPckg.RowData(grdPckg.row) > 0)
            Unload frmSearch1
            Set frmSearch1 = Nothing
        End If
    
    Case 4:
        frmPckgExprt.Show vbModal
        
    Case 6:
        load frmTourBoardUpload
        frmTourBoardUpload.Show vbModal
    
    Case 8:   'close
        Unload Me
    
    End Select
    If grdPckg.TextMatrix(grdPckg.row, 4) = "On Sale" Or grdPckg.TextMatrix(grdPckg.row, 4) = "Closed" Then
        mnu(3).enabled = False
    Else
        mnu(3).enabled = prvModify
    End If

End Sub
Private Sub Form_Activate()
    On Error Resume Next
    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If
    
    Me.optmnu(0).enabled = prvModify
    Me.optmnu(1).enabled = prvDelete
    Me.optmnu(2).enabled = prvModify
    Me.optmnu(4).enabled = prvModify
    Me.optmnu(6).enabled = prvModify
    Me.optmnu(7).enabled = prvModify
    Me.mnu(3).enabled = prvModify
    Me.mnu(4).enabled = prvModify
    Me.daymnu(1).enabled = prvDelete
    Me.daymnu(2).enabled = prvModify
    Me.rptmnu(5).Visible = secUsrAdmin
    Me.rptmnu(6).Visible = secUsrAdmin
    If grdPckg.TextMatrix(grdPckg.row, 4) = "On Sale" Or grdPckg.TextMatrix(grdPckg.row, 4) = "Closed" Then
        mnu(3).enabled = False
    Else
        mnu(3).enabled = prvModify
    End If

End Sub
Private Sub Form_KeyPress(KeyAscii As Integer)
    If TypeOf Screen.ActiveControl Is TextBox Then
        KeyAscii = 0
    End If
End Sub
Private Sub Form_Load()
   
    Call InitForm(Me)
    Call PlaceForm(Me)
    
    'assign help file
    App.HelpFile = GetAppName() & gHLPDIR & gHLPFLE
    Me.HelpContextID = 0   'main help screen
    
    cmdMain(1).enabled = False
    cmdMain(2).enabled = False
    
    grdPckg.enabled = True
    daymnu(4).enabled = False
    daymnu(5).enabled = False
    mnu(5).enabled = False
    rptmnu(2).enabled = False
    
    txtDetail.Visible = False
    
    grdPckg.Cols = 21
    grdPckg.row = 0
    grdPckg.ColWidth(0) = 200
    grdPckg.col = 1
    grdPckg.ColWidth(1) = 600
    grdPckg.Text = "Id"
    grdPckg.col = 2
    grdPckg.ColWidth(2) = 5000
    grdPckg.ColAlignment(2) = 0
    grdPckg.Text = "Name"
    grdPckg.col = 3
    grdPckg.ColWidth(3) = 1000
    grdPckg.Text = "Type"
    grdPckg.col = 4
    grdPckg.ColWidth(4) = 1000
    grdPckg.Text = "Status"
    grdPckg.col = 5
    grdPckg.ColWidth(5) = 500
    grdPckg.Text = "Days"
    grdPckg.col = 6
    grdPckg.ColWidth(6) = 500
    grdPckg.Text = "Pax"
    grdPckg.col = 7
    grdPckg.ColWidth(7) = 1100
    grdPckg.Text = "Creation Date"
    grdPckg.col = 8
    grdPckg.ColWidth(8) = 1000
    grdPckg.Text = "Created By"
    grdPckg.col = 9
    grdPckg.ColWidth(9) = 0
    grdPckg.col = 10
    grdPckg.Text = "Brand"
    grdPckg.ColWidth(10) = 1200
    grdPckg.col = 11
    grdPckg.Text = "Market"
    grdPckg.ColWidth(11) = 1200
    grdPckg.col = 12
    grdPckg.Text = "Class"
    grdPckg.ColWidth(12) = 1200
    grdPckg.col = 13
    ' APP-3011
    grdPckg.Text = "Sage Code"
    grdPckg.ColWidth(13) = 1200
    grdPckg.col = 14
    grdPckg.Text = "Int Sale"
    grdPckg.ColWidth(14) = 850
    grdPckg.col = 15
    grdPckg.Text = "Trade"
    grdPckg.ColWidth(15) = 850
    grdPckg.col = 16
    grdPckg.Text = "Consumer"
    grdPckg.ColWidth(16) = 850
    grdPckg.col = 17
    grdPckg.Text = "Email Bkg"
    grdPckg.ColWidth(17) = 850
    grdPckg.col = 18
    ' APP-3011
    grdPckg.Text = "Web API"
    grdPckg.ColWidth(18) = 850
    grdPckg.col = 19
    grdPckg.Text = "Dept. Time"
    grdPckg.ColWidth(19) = 1000
    grdPckg.col = 20
    grdPckg.Text = "Upgrade Grp"
    grdPckg.ColWidth(20) = 1000
    
    grdPckg.row = 1
End Sub
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If cmdMain(1).enabled Then
        If MsgBox("You've made changes without SAVING.  Are you sure you want to CLOSE ?", vbYesNo + vbQuestion, GetAppTitle) <> vbYes Then
            Cancel = True
            Exit Sub
        End If
    End If
End Sub
Private Sub Form_Resize()
    Call ResizeMe(Me)
End Sub
Private Sub grdPckg_Click()
Dim txtSQL$
Dim rcds&
Dim i As Long
Dim j As Long
Dim k As Long
Dim priceNode As MSComctlLib.Node
    
    If grdPckg.RowData(grdPckg.row) <= 0 Then Exit Sub
        
    If cmdMain(1).enabled Then
        If MsgBox("You've made changes without SAVING.  Are you sure you want to Reset the Layout?", vbYesNo, GetAppTitle) <> vbYes Then Exit Sub
    End If
    
    opt(0).Value = True
    lstDep.clear
    trvPrice.Nodes.clear
    
    ' Save the currently selected Package Upgrade Group
    sCurrentPackageUpgradeGroup = ""
    iCurrentUpgradeOptionGroup = 0
    iNewPackageUpgradeGroup = 0
    If Trim$(grdPckg.TextMatrix(grdPckg.row, 20)) <> "" Then
        sCurrentPackageUpgradeGroup = "(" & Trim$(grdPckg.TextMatrix(grdPckg.row, 20)) & ")"
        iCurrentUpgradeOptionGroup = Val(mId$(grdPckg.TextMatrix(grdPckg.row, 20), 2))
    End If
    
'KC TP 9/10/2001
'Determine whether this package is a precursor or variation.
'Store for later use when saving layout items.

    tourStatus = 0
    txtSQL$ = "SELECT TOP 1 tour_id, precursor FROM tour WHERE package_id = " & grdPckg.RowData(grdPckg.row)
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        TourID = RECSET(0)("tour_id")
        tourStatus = RECSET(0)("precursor")
        If tourStatus = 0 Then
            Me.Caption = "Variation Package [#" & grdPckg.RowData(grdPckg.row) & " - " & Format(grdPckg.TextMatrix(grdPckg.row, 2)) & "]"
        Else
            Me.Caption = "Precursor Package [#" & grdPckg.RowData(grdPckg.row) & " - " & Format(grdPckg.TextMatrix(grdPckg.row, 2)) & "]"
        End If
    Else
        tourStatus = 2
        Me.Caption = "Package [#" & grdPckg.RowData(grdPckg.row) & " - " & Format(grdPckg.TextMatrix(grdPckg.row, 2)) & "]"
    End If
    
    If grdPckg.TextMatrix(grdPckg.row, 4) = "On Sale" Or grdPckg.TextMatrix(grdPckg.row, 4) = "Closed" Then
        mnu(3).enabled = False
    Else
        mnu(3).enabled = prvModify
    End If
    
    ReDim item_id(0)    'initialise package array
    ReDim sub_id(0)     'initialise subpackage array
    
    Call LoadDepartures     'kc MOD TP 23/7/01
        
    'Delete any previous packages changes relating to this package
    txtSQL$ = "DELETE FROM dbo.package_detail_supplier_change WHERE package_id = " & grdPckg.RowData(grdPckg.row) & " AND usr_id = '" & FixQuote(gUSRID) & "'"
    rcds& = ATTEMPT(0, TRANSACTION, txtSQL$, True)

    'ph 05.10.2005 Replace dynamic SQL statement with stored procedure to improve performance.
    txtSQL$ = "EXEC usp_get_package_layout_items " & grdPckg.RowData(grdPckg.row)
    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
    If rcds& > 0 Then
        i = 0
        j = 0
        Do Until RECSET(0).EOF
            If RECSET(0)("supplier_type") <> 9 Then
                If i = 0 Or item_id(i).contract_id <> RECSET(0)("contract_id") Or item_id(i).supplier_id <> RECSET(0)("supplier_id") Or item_id(i).supplier_type <> RECSET(0)("supplier_type") Or item_id(i).room_type_id <> RECSET(0)("room_type_id") Or item_id(i).code1 <> RECSET(0)("code1") Or item_id(i).start_day <> RECSET(0)("start_day") Or item_id(i).start_time <> RECSET(0)("start_time") Then
                    j = j + 1
                End If
            Else
                If i = 0 Or item_id(i).contract_id <> RECSET(0)("contract_id") Or item_id(i).supplier_id <> RECSET(0)("supplier_id") Or item_id(i).supplier_type <> RECSET(0)("supplier_type") Or item_id(i).room_type_id <> RECSET(0)("room_type_id") Or item_id(i).code1 <> RECSET(0)("code1") Or item_id(i).start_day <> RECSET(0)("start_day") Or item_id(i).start_time <> RECSET(0)("start_time") Or item_id(i).Class <> RECSET(0)("class") Or Trim(item_id(i).comments) <> Trim(RECSET(0)("comments")) Or item_id(i).link <> RECSET(0)("link_id") Then
                    j = j + 1
                End If
            End If
            
            i = i + 1
            ReDim Preserve item_id(UBound(item_id) + 1)
            item_id(i).counter = j
            item_id(i).package_id = RECSET(0)("sub_package_id")
            item_id(i).contract_id = RECSET(0)("contract_id")
            If IsNull(RECSET(0)("supplier_id")) Then
                item_id(i).supplier_id = 0
                item_id(i).supplier_name = ""
            Else
                item_id(i).supplier_id = RECSET(0)("supplier_id")
                item_id(i).supplier_name = RECSET(0)("supplier_name")
            End If
            item_id(i).supplier_type = RECSET(0)("supplier_type")
            item_id(i).room_type_id = RECSET(0)("room_type_id")
            item_id(i).code1 = RECSET(0)("code1")
            item_id(i).start_day = RECSET(0)("start_day")
            item_id(i).start_date = RECSET(0)("start_date")
            item_id(i).end_date = RECSET(0)("end_date")
            item_id(i).start_time = RECSET(0)("start_time")
            item_id(i).no_days = RECSET(0)("no_days")
            item_id(i).extend = RECSET(0)("extend_stay")
            item_id(i).est_cost = RECSET(0)("est_cost")
            item_id(i).item_type = RECSET(0)("item_type")
            item_id(i).invoice = RECSET(0)("invoice")
            item_id(i).voucher = RECSET(0)("voucher")
            item_id(i).pool_code = RECSET(0)("pool_code")
            item_id(i).comments = RECSET(0)("comments")
            item_id(i).comments2 = RECSET(0)("comments2")
            item_id(i).non_comm = RECSET(0)("non_commission")
            item_id(i).consolidate = RECSET(0)("consolidate_mul")
            item_id(i).div_pax = RECSET(0)("div_pax")
            item_id(i).air_type = Format(RECSET(0)("air_detail"))
            item_id(i).Class = Format(RECSET(0)("class"))
            item_id(i).flight = RECSET(0)("flight_no")
            item_id(i).link = Val(Format(RECSET(0)("link_id")))
            item_id(i).link_group = RECSET(0)("link_group")
            item_id(i).link_text = RECSET(0)("link_text")
            item_id(i).gst_tax = RECSET(0)("gst_tax")
            item_id(i).currency_code = RECSET(0)("currency_code")
            item_id(i).dow = RECSET(0)("days_of_week")
            If IsNull(RECSET(0)("item_desc")) Then
                item_id(i).item_desc = ""
            Else
                item_id(i).item_desc = RECSET(0)("item_desc")
            End If
            If IsNull(RECSET(0)("city_id")) Then
                item_id(i).city_id = 0
            Else
                item_id(i).city_id = RECSET(0)("city_id")
            End If
            item_id(i).office_id = RECSET(0)("office_id")   'kc mod 142
            item_id(i).department_id = RECSET(0)("department_id")   'kc mod 142
            item_id(i).UTC_offset = RECSET(0)("UTC_offset")   'kc UTC
            item_id(i).price_build = RECSET(0)("price_build")   'kc Pricing 15/10/01
            item_id(i).itin_ID = RECSET(0)("itinerary_id")
            item_id(i).address = Format(RECSET(0)("service_address"))
            item_id(i).use_pckg_comm = RECSET(0)("use_pckg_comm")
            item_id(i).layout_desc = NullToS(RECSET(0)("layout_desc"))
            item_id(i).city_name = RECSET(0)("city_name")
            item_id(i).start_daya = RECSET(0)("start_daya")
            RECSET(0).MoveNext
        Loop
    End If

    txtSQL$ = "EXEC usp_get_package_subpackage_items " & grdPckg.RowData(grdPckg.row)
    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
    If rcds& > 0 Then
        k = 0
        Do Until RECSET(0).EOF
            If k = 0 Or item_id(i).contract_id <> RECSET(0)("contract_id") Or item_id(i).supplier_id <> RECSET(0)("supplier_id") Or item_id(i).supplier_type <> RECSET(0)("supplier_type") Or item_id(i).room_type_id <> RECSET(0)("room_type_id") Or item_id(i).code1 <> RECSET(0)("code1") Or item_id(i).start_day <> RECSET(0)("start_day") Or item_id(i).start_time <> RECSET(0)("start_time") Then
                j = j + 1
            End If
            k = k + 1
            ReDim Preserve sub_id(UBound(sub_id) + 1)
            sub_id(k).counter = j
            sub_id(k).package_id = RECSET(0)("sub_package_id")
            sub_id(k).contract_id = RECSET(0)("contract_id")
            sub_id(k).supplier_id = RECSET(0)("supplier_id")
            sub_id(k).supplier_name = RECSET(0)("supplier_name")
            sub_id(k).supplier_type = RECSET(0)("supplier_type")
            sub_id(k).room_type_id = RECSET(0)("room_type_id")
            sub_id(k).code1 = RECSET(0)("code1")
            sub_id(k).start_day = RECSET(0)("start_day")
            sub_id(k).start_date = RECSET(0)("start_date")
            sub_id(k).end_date = RECSET(0)("end_date")
            sub_id(k).start_time = RECSET(0)("start_time")
            sub_id(k).no_days = RECSET(0)("no_days")
            sub_id(k).extend = RECSET(0)("extend_stay")
            sub_id(k).est_cost = RECSET(0)("est_cost")
            sub_id(k).item_type = RECSET(0)("item_type")
            sub_id(k).invoice = RECSET(0)("invoice")
            sub_id(k).voucher = RECSET(0)("voucher")
            sub_id(k).pool_code = RECSET(0)("pool_code")
            sub_id(k).comments = RECSET(0)("comments")
            sub_id(k).comments2 = RECSET(0)("comments2")
            sub_id(k).non_comm = RECSET(0)("non_commission")
            sub_id(k).consolidate = RECSET(0)("consolidate_mul")
            sub_id(k).div_pax = RECSET(0)("div_pax")
            sub_id(k).air_type = Format(RECSET(0)("air_detail"))
            sub_id(k).Class = Format(RECSET(0)("class"))
            sub_id(k).flight = RECSET(0)("flight_no")
            sub_id(k).link = Val(Format(RECSET(0)("sub_link_id")))
            sub_id(k).link_group = RECSET(0)("link_group")
            sub_id(k).link_text = RECSET(0)("link_text")
            sub_id(k).gst_tax = RECSET(0)("gst_tax")
            sub_id(k).currency_code = RECSET(0)("currency_code")
            sub_id(k).dow = RECSET(0)("days_of_week")
            sub_id(k).item_desc = Trim(RECSET(0)("item_desc"))
            sub_id(k).city_id = Trim(RECSET(0)("city_id"))
            sub_id(k).office_id = Trim(RECSET(0)("office_id"))  'kc mod 142
            sub_id(k).department_id = Trim(RECSET(0)("department_id"))  'kc mod 142
            sub_id(k).UTC_offset = Trim(RECSET(0)("UTC_offset"))  'kc UTC
            sub_id(k).price_build = Trim(RECSET(0)("price_build"))  'kc pricing 15/10/01
            sub_id(k).itin_ID = Trim(RECSET(0)("itinerary_id"))
            sub_id(k).address = Format(RECSET(0)("service_address"))
            sub_id(k).use_pckg_comm = RECSET(0)("use_pckg_comm")
            sub_id(k).layout_desc = NullToS(RECSET(0)("layout_desc"))
            sub_id(k).city_name = RECSET(0)("city_name")
            sub_id(k).start_daya = RECSET(0)("start_daya")
            RECSET(0).MoveNext
        Loop
    End If
    
    Call LoadLayout
    
LOP:
 
  
End Sub
Private Sub grdPckg_DblClick()
    If grdPckg.RowData(grdPckg.row) > 0 Then
        If prvModify = True Then
            Call optmnu_Click(2)
        End If
    Else
        Call flemnu_Click(0)
    End If
End Sub
Private Sub grdPckg_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = vbRightButton Then
        PopupMenu mnu(2)
    End If
    If grdPckg.TextMatrix(grdPckg.row, 4) = "On Sale" Or grdPckg.TextMatrix(grdPckg.row, 4) = "Closed" Then
        mnu(3).enabled = False
    Else
        mnu(3).enabled = prvModify
    End If

End Sub

Private Sub grdPckg_RowColChange()
    If grdPckg.RowData(grdPckg.row) <= 0 Then Exit Sub
    grdPckg_Click
End Sub

Private Sub msgmnu_Click(Index As Integer)
'KC TP MOD 23/7/01
'New subroutine to process correspondence to the vendor
    Select Case Index
    Case 0:     'Booking letters
    
    Case 1:     'Rebooking letters
    
    Case 2:     'Confirmation letters
    
    Case 3:     'View correspondence
        If grdPckg.RowData(grdPckg.row) <= 0 Then Exit Sub
        
        load frmMessage
        frmMessage.lbl(0).Tag = "P"
        frmMessage.tagData = grdPckg.RowData(grdPckg.row)
        frmMessage.Show vbModal
        
    End Select

End Sub
Private Sub opt_Click(Index As Integer)
    If grdPckg.RowData(grdPckg.row) <= 0 Then Exit Sub
    Call LoadLayout
End Sub
Private Sub optmnu_Click(Index As Integer)
Dim clp$
Dim i, j As Integer
Dim rval%
Dim txtSQL$
    
    Select Case Index
    Case 0:   'add
        cmdMain(1).enabled = False
        cmdMain(2).enabled = False
        For i = 0 To 6
            If i <> 3 And i <> 1 Then
                mnu(i).enabled = True
            End If
        Next
        grdPckg.enabled = True
        daymnu(4).enabled = False
        daymnu(5).enabled = False
        
        gMODIFY = False
        
        load frmAddPackage
        frmAddPackage.Caption = "Add " & frmAddPackage.Caption
        frmAddPackage.Show vbModal
        If gCHANGE And Len(Trim(frmAddPackage.Tag)) > 0 Then
            saveFindTxt = "package_id = " & frmAddPackage.Tag
            Call LoadPackage(saveFindTxt)
            grdPckg_Click
        End If
        Unload frmAddPackage
        Set frmAddPackage = Nothing
        
    Case 1:   'delete
        If grdPckg.RowData(grdPckg.row) <= 0 Then Exit Sub
        
        txtSQL$ = "SELECT TOP 1 package_id FROM fit_trip_detail_supplier WHERE package_id = " & grdPckg.RowData(grdPckg.row) & " OR sub_package_id = " & grdPckg.RowData(grdPckg.row)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Call MsgBox("This package is used in reservations.  It can not be deleted at this time.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        If MsgBox("Are you sure you want to DELETE all of the Package information for Package [" & grdPckg.RowData(grdPckg.row) & "]?", vbYesNo, GetAppTitle) = vbNo Then Exit Sub
        
        txtSQL$ = "DELETE FROM package_header WHERE package_id = " & grdPckg.RowData(grdPckg.row)
        Call ATTEMPT(0, TRANSACTION, txtSQL$, False)
           
        Call LoadPackage(saveFindTxt)
        
    Case 2:   'modify
        If grdPckg.RowData(grdPckg.row) <= 0 Then Exit Sub
        
        gMODIFY = True
        load frmAddPackage
        frmAddPackage.Caption = "Modify " & frmAddPackage.Caption & " [" & Format(grdPckg.Text) & "]"
        
        'id
        frmAddPackage.Tag = grdPckg.RowData(grdPckg.row)
        frmAddPackage.Show vbModal
        If gCHANGE Then
            If gSAVEAS And Len(Trim(frmAddPackage.Tag)) > 0 Then
                saveFindTxt = "package_id = " & frmAddPackage.Tag
                Call LoadPackage(saveFindTxt)
            Else
                For i = 1 To grdPckg.Rows - 1
                    If grdPckg.RowData(i) = Val(frmAddPackage.Tag) Then
                        grdPckg.TextMatrix(i, 2) = Trim(frmAddPackage.txtItem(5)) & " - " & Trim(frmAddPackage.txtItem(1).Text)
                        grdPckg.TextMatrix(i, 3) = frmAddPackage.cmbPckg.Text
                        grdPckg.TextMatrix(i, 4) = frmAddPackage.cmbStatus.Text
                        grdPckg.TextMatrix(i, 5) = frmAddPackage.txtItem(4).Text
                        If Val(frmAddPackage.txtPaxDays.Text) = 0 Then
                            grdPckg.TextMatrix(i, 6) = ""
                        Else
                            grdPckg.TextMatrix(i, 6) = frmAddPackage.txtPaxDays.Text
                        End If
                        grdPckg.TextMatrix(i, 7) = frmAddPackage.txtItem(2).Text
                        
                        If frmAddPackage.cmbUsr.ListIndex > -1 Then
                            grdPckg.TextMatrix(i, 8) = Trim(frmAddPackage.cmbUsr.List(frmAddPackage.cmbUsr.ListIndex))
                        Else
                            grdPckg.TextMatrix(i, 8) = ""
                        End If
                        
                        'ph mod1782 9.11.2005 Update all fields in grdPckg not just the first 8.
                        If frmAddPackage.cmbBrand.ListIndex > -1 Then
                            grdPckg.TextMatrix(i, 10) = Trim(frmAddPackage.cmbBrand.List(frmAddPackage.cmbBrand.ListIndex))
                        Else
                            grdPckg.TextMatrix(i, 10) = ""
                        End If
                        If frmAddPackage.cmbMarket.ListIndex > -1 Then
                            grdPckg.TextMatrix(i, 11) = Trim(frmAddPackage.cmbMarket.List(frmAddPackage.cmbMarket.ListIndex))
                        Else
                            grdPckg.TextMatrix(i, 11) = ""
                        End If
                        If frmAddPackage.cmbClassification.ListIndex > -1 Then
                            grdPckg.TextMatrix(i, 12) = Trim(frmAddPackage.cmbClassification.List(frmAddPackage.cmbClassification.ListIndex))
                        Else
                            grdPckg.TextMatrix(i, 12) = ""
                        End If
                        
                        grdPckg.TextMatrix(i, 13) = frmAddPackage.txtGLCode
                        
                        For j = 0 To 2
                            If frmAddPackage.ChkSale(j).Value = 1 Then
                                grdPckg.TextMatrix(i, 14 + j) = "Yes"
                            Else
                                grdPckg.TextMatrix(i, 14 + j) = "No"
                            End If
                        Next j
                        
                        If frmAddPackage.chkEmailForm.Value = 1 Then
                            grdPckg.TextMatrix(i, 17) = "Yes"
                        Else
                            grdPckg.TextMatrix(i, 17) = "No"
                        End If
                        
                        If frmAddPackage.ChkSale(3).Value = 1 Then
                            grdPckg.TextMatrix(i, 18) = "Yes"
                        Else
                            grdPckg.TextMatrix(i, 18) = "No"
                        End If
                        
                        ' Update the Upgrade Group
                        If frmAddPackage.cmbPackageUpgradeGroup.ListIndex > 0 Then
                            grdPckg.TextMatrix(i, 20) = Trim(frmAddPackage.cmbPackageUpgradeGroup.List(frmAddPackage.cmbPackageUpgradeGroup.ListIndex))
                        Else
                            grdPckg.TextMatrix(i, 20) = ""
                        End If
                        
                        Call grdPckg_Click
                        Exit For
                    End If
                Next i
            End If
            Unload frmAddPackage
            Set frmAddPackage = Nothing
        End If
           
    Case 4:     'Departure Dates
        If grdPckg.RowData(grdPckg.row) <= 0 Then Exit Sub
        
        cmdMain(1).enabled = False
        cmdMain(2).enabled = False
        For i = 0 To 6
            If i <> 3 And i <> 1 Then
                mnu(i).enabled = True
            End If
        Next
        mnu(4).enabled = prvModify
        grdPckg.enabled = True
        daymnu(4).enabled = False
        daymnu(5).enabled = False
        
        gCHANGE = False
        
        load frmPckgDep
        frmPckgDep.Caption = "Add " & frmPckgDep.Caption
        frmPckgDep.Tag = grdPckg.RowData(grdPckg.row)
        frmPckgDep.Show vbModal
        
        If gCHANGE Then
            Call grdPckg_Click
        End If
        
    Case 5      'Dash
    
    Case 6:     'dc-mod #1275 2013-05-23 Build Pax Itinerary
        If grdPckg.RowData(grdPckg.row) <= 0 Then Exit Sub  'check to see if data has been loaded into grdPckg
        load frmAddItin2
        frmAddItin2.Caption = frmAddItin2.Caption & " [Package #" & Format(grdPckg.RowData(grdPckg.row)) & "]"
        frmAddItin2.Tag = grdPckg.RowData(grdPckg.row)
        frmAddItin2.txtItinerary = "#" & Format(grdPckg.RowData(grdPckg.row)) & " - " & Format(grdPckg.TextMatrix(grdPckg.row, 2))
        frmAddItin2.txtItineraryId = "I-" & Split(Format(grdPckg.TextMatrix(grdPckg.row, 2)))(0) & "-?_"
        frmAddItin2.txtDateRange = "1-" & Format(grdPckg.TextMatrix(grdPckg.row, 5))
        frmAddItin2.txtDateRangeMax = Format(grdPckg.TextMatrix(grdPckg.row, 5))
        If lstDep.ListIndex > 0 Then
            If InStr(lstDep.List(lstDep.ListIndex), "-") > 0 Then
                frmAddItin2.dtpickFrom(0).Value = Trim(Left(lstDep.List(lstDep.ListIndex), InStr(lstDep.List(lstDep.ListIndex), "-") - 1))
            Else
                frmAddItin2.dtpickFrom(0).Value = Trim(Left(lstDep.List(lstDep.ListIndex), InStr(lstDep.List(lstDep.ListIndex), "(") - 1))
            End If
            frmAddItin2.dtpickFrom(1).Value = "31/12/2050" '& (Year(frmAddItin2.dtpickFrom(0).Value) + 30)
        Else
            frmAddItin2.dtpickFrom(0).Value = dateTime.Now
            frmAddItin2.dtpickFrom(1).Value = "31/12/2050" '& (Year(dateTime.Now) + 30)
        End If
        frmAddItin2.Show vbModal
        Call LoadLayout
                ' dc-mod #1275 end
    
    Case 7:     'Manage Itinerary
        If grdPckg.RowData(grdPckg.row) <= 0 Then Exit Sub  'check to see if data has been loaded into grdPckg
        
        load frmItin1
        frmItin1.Caption = frmItin1.Caption & " [Package #" & Format(grdPckg.RowData(grdPckg.row)) & "]"
        frmItin1.Tag = grdPckg.RowData(grdPckg.row)
        frmItin1.lbl(0).Tag = "P"
        frmItin1.txtTourSeries = tourStatus
        frmItin1.Show vbModal
        Call LoadLayout
        
    Case 8:     'Manage Itinerary
        If grdPckg.RowData(grdPckg.row) <= 0 Then Exit Sub  'check to see if data has been loaded into grdPckg
        
        load frmItinChg
        frmItinChg.Caption = frmItinChg.Caption & " [Package #" & Format(grdPckg.RowData(grdPckg.row)) & "]"
        frmItinChg.Tag = grdPckg.RowData(grdPckg.row)
        frmItinChg.txtTourSeries = tourStatus
        frmItinChg.lbl(0).Tag = "P"
        frmItinChg.Show vbModal
        Call LoadLayout
        
    Case 9:     'Manage General Ledger Classification codes
        frmGLClassification.Show vbModal
        
    Case 10:     'notations
        If grdPckg.RowData(grdPckg.row) > 0 Then
            load frmNotation
            frmNotation.Tag = Me.Tag
            frmNotation.tagData = grdPckg.RowData(grdPckg.row)
            frmNotation.lbl(1).Tag = "P"
            frmNotation.Caption = frmNotation.Caption & " for [Package #" & grdPckg.RowData(grdPckg.row) & "]"     'Title captions
            frmNotation.Show vbModal
        Else
            load frmNotation
            frmNotation.Tag = Me.Tag
            frmNotation.tagData = 0
            frmNotation.Show vbModal
        End If
        
    Case 13:        'Rules
        If grdPckg.RowData(grdPckg.row) <= 0 Then Exit Sub  'check to see if data has been loaded into grdCnt
        
        load frmRule
        frmRule.Tag = Me.Tag
        frmRule.Caption = frmRule.Caption & " [Package #" & Format(grdPckg.RowData(grdPckg.row)) & "]"
        frmRule.tagData = grdPckg.RowData(grdPckg.row)
        frmRule.lstRule.Tag = "P"
        frmRule.lblDesc.Caption = "Package: " & grdPckg.TextMatrix(grdPckg.row, 2)
        frmRule.Show vbModal
        
    End Select

End Sub

Private Sub LoadPackage(ByVal findTxt)
Dim txtSQL
    If Len(Trim(findTxt)) <= 0 Then Exit Sub

    Me.Caption = title
    lstDep.clear
    trvPrice.Nodes.clear
    trvDetail.Nodes.clear
    ' APP-3119
    txtSQL = "SELECT DISTINCT package_id, package_id AS pckg_id, " & _
        "pckg_description, type_description, status, " & _
        "no_days, Pax_Days, creation_date, creator_id, " & _
        "pckg_type, brand_description, " & _
        "market_description, classification_description, gl.products, " & _
        "internal_sale_desc, travel_trade_desc, consumer_web_desc, " & _
        "CASE email_booking_form WHEN 1 THEN 'Yes' ELSE 'No' END As email_booking_form, " & _
        "CASE consumer_web_api WHEN 1 THEN 'Yes' ELSE 'No' END As consumer_web_api, " & _
        "dept_time, Option_group " & _
        "FROM package_header_view " & _
        "Full Join GLCodeClassification gl on " & _
        "brand_id = gl.Brand and " & _
        "pckg_type = gl.PackageType and " & _
        "tour_market_id = gl.TourMarket and " & _
        "tour_classification_id = gl.TourClass " & _
        " Where " & findTxt
    If srtmnu(0).checked Then
        txtSQL = txtSQL & " ORDER BY creation_date"
    ElseIf srtmnu(1).checked Then
        txtSQL = txtSQL & " ORDER BY creator_id"
    ElseIf srtmnu(2).checked Then
        txtSQL = txtSQL & " ORDER BY package_id"
    ElseIf srtmnu(3).checked Then
        txtSQL = txtSQL & " ORDER BY pckg_description"
    ElseIf srtmnu(4).checked Then
        txtSQL = txtSQL & " ORDER BY status"
    End If
    
    ' APP-3011
    If LoadGrid(grdPckg, txtSQL, "Id" & vbTab & "Name" & vbTab & "Type" & vbTab & "Status" & vbTab & "Days" & vbTab & "Pax" & vbTab & "Creation Date" & vbTab & "Created By" & vbTab & "PkgType" & vbTab & "Brand" & vbTab & "Market" & vbTab & "Class" & vbTab & "Sage Code" & vbTab & "Int Sale" & vbTab & "Trade" & vbTab & "Consumer" & vbTab & "Email Bkg" & vbTab & "Web API" & vbTab & "Dept. Time" & vbTab & "Upgrade Grp") > 0 Then
    
        grdPckg.ColAlignment(1) = 1
        grdPckg.row = grdPckg.FixedRows     'Set to first nonfixed row
        Call grdPckg_Click
        'Highlight the first row
        grdPckg.ColSel = 1
        grdPckg.ColSel = 2
        grdPckg.ColSel = 3
        grdPckg.ColSel = 4
        grdPckg.ColSel = 5
        grdPckg.ColSel = 6
        grdPckg.ColSel = 7
        grdPckg.ColSel = 8
        grdPckg.ColSel = 9
        grdPckg.ColSel = 10
        grdPckg.ColSel = 11
        grdPckg.ColSel = 12
        grdPckg.ColSel = 13
        grdPckg.ColSel = 14
        grdPckg.ColSel = 15
        grdPckg.ColSel = 16
        grdPckg.ColSel = 17
        grdPckg.ColSel = 18
        grdPckg.ColSel = 19
        grdPckg.ColSel = 20
    End If
    
End Sub

Private Sub lstDep_Click()
Dim txtSQL$, clp1$, sale$
Dim i As Integer
Dim priceNode As Nodes
Dim tempNode As Nodes

    If grdPckg.RowData(grdPckg.row) <= 0 Then Exit Sub
    If lstDep.ListCount <= 0 Then Exit Sub
    trvPrice.Nodes.clear
    
    If lstDep.ListIndex > 0 Then
        i = 0
        If lbl(2).Tag = 1 Then
            txtSQL$ = "SELECT price_config_id, price_desc FROM package_price WHERE package_id = " & grdPckg.RowData(grdPckg.row) & " AND start_date = CONVERT(datetime, '" & Trim(Left(lstDep.List(lstDep.ListIndex), InStr(lstDep.List(lstDep.ListIndex), "(") - 1)) & "') AND price_config_id > 0 GROUP BY price_config_id, price_desc ORDER BY price_config_id"
        ElseIf lbl(2).Tag = 2 Then
            txtSQL$ = "SELECT price_config_id, price_desc FROM package_price WHERE package_id = " & grdPckg.RowData(grdPckg.row) & " AND start_date = CONVERT(datetime, '" & Trim(Left(lstDep.List(lstDep.ListIndex), InStr(lstDep.List(lstDep.ListIndex), "-") - 1)) & "') AND end_date = CONVERT(datetime, '" & Trim(mId(lstDep.List(lstDep.ListIndex), InStr(lstDep.List(lstDep.ListIndex), "-") + 1, 12)) & "') AND price_config_id > 0 GROUP BY price_config_id, price_desc ORDER BY price_config_id"
        End If
        If ATTEMPT(1, QUERY, txtSQL, True) > 0 Then
            Do Until RECSET(1).EOF
                If lbl(2).Tag = 1 Then
                    txtSQL$ = "SELECT DISTINCT price_config_id, pax_quantity, price, air_price, lookup.description AS pax_type_text, pax_type, sale_curr FROM package_price, lookup WHERE package_price.pax_type = lookup.id AND lookup.type = 'FIT PRICE CATEGORY' AND package_id = " & grdPckg.RowData(grdPckg.row) & " AND start_date = CONVERT(datetime, '" & Trim(Left(lstDep.List(lstDep.ListIndex), InStr(lstDep.List(lstDep.ListIndex), "(") - 1)) & "') AND guest_config_id > 0 AND price_config_id = " & RECSET(1)("price_config_id") & " AND sale_code = '' ORDER BY price_config_id, sale_curr, pax_type"
                ElseIf lbl(2).Tag = 2 Then
                    txtSQL$ = "SELECT DISTINCT price_config_id, pax_quantity, price, air_price, lookup.description AS pax_type_text, pax_type, sale_curr FROM package_price, lookup WHERE package_price.pax_type = lookup.id AND lookup.type = 'FIT PRICE CATEGORY' AND package_id = " & grdPckg.RowData(grdPckg.row) & " AND start_date = CONVERT(datetime, '" & Trim(Left(lstDep.List(lstDep.ListIndex), InStr(lstDep.List(lstDep.ListIndex), "-") - 1)) & "') AND end_date = CONVERT(datetime, '" & Trim(mId(lstDep.List(lstDep.ListIndex), InStr(lstDep.List(lstDep.ListIndex), "-") + 1, 12)) & "') AND guest_config_id > 0 AND price_config_id = " & RECSET(1)("price_config_id") & " AND sale_code = '' ORDER BY price_config_id, sale_curr, pax_type"
                End If
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    Do Until RECSET(0).EOF
                        If i <> RECSET(0)("price_config_id") Then
                            trvPrice.Nodes.Add , tvwNext, "Price" & RECSET(0)("price_config_id"), RECSET(1)("price_desc")
                            trvPrice.Nodes.Add "Price" & RECSET(0)("price_config_id"), tvwChild, "Land" & RECSET(0)("price_config_id"), "Land Only"
                            trvPrice.Nodes(trvPrice.Nodes.count - 1).Expanded = True
                            If RECSET(0)("air_price") > 0 Then
                                trvPrice.Nodes.Add "Price" & RECSET(0)("price_config_id"), tvwChild, "Air" & RECSET(0)("price_config_id"), "Land & Air"
                                trvPrice.Nodes(trvPrice.Nodes.count - 1).Expanded = True
                            End If
                        End If
                        trvPrice.Nodes.Add "Land" & RECSET(0)("price_config_id"), tvwChild, , RECSET(0)("pax_quantity") & " * " & RECSET(0)("pax_type_text") & " - " & RECSET(0)("sale_curr") & " (" & FormatCurrency(RECSET(0)("price")) & ")"
                        trvPrice.Nodes(trvPrice.Nodes.count - 1).Expanded = True
                        If RECSET(0)("air_price") > 0 Then
'                            trvPrice.Nodes.Add "Air" & RECSET(0)("price_config_id"), tvwChild, , RECSET(0)("pax_quantity") & " * " & RECSET(0)("pax_type_text") & " (" & FormatCurrency(RECSET(0)("price") + RECSET(0)("air_price")) & ")"
'                            trvPrice.Nodes(trvPrice.Nodes.Count - 1).Expanded = True
                        End If
                        i = RECSET(0)("price_config_id")
                        RECSET(0).MoveNext
                    Loop
                End If
                RECSET(1).MoveNext
            Loop
        End If
    Else
        trvPrice.Refresh
    End If
    
    Call LoadLayout

End Sub
Private Sub prcmnu_Click(Index As Integer)
Dim sale_curr As String
Dim txtSQL$
Dim i As Integer
Dim ret_code As Integer
Dim price_ok As String
Dim rcds&
Dim cmd As New ADODB.Command
Dim error As ADODB.error
Dim smp As VB6MousePointer

    smp = GetMousePointer
    
    If lstDep.ListCount <= 0 Then
        Call MsgBox("Departure Dates must be entered first.", vbExclamation, GetAppTitle)
        Exit Sub
    End If
  
    Select Case Index
    Case 0:         'Categories
        If grdPckg.RowData(grdPckg.row) <= 0 Then Exit Sub
        
        load frmPckgPrice
        gCHANGE = False
        frmPckgPrice.Tag = grdPckg.RowData(grdPckg.row)
        frmPckgPrice.lbl(1).Tag = lbl(2).Tag
        frmPckgPrice.Caption = frmPckgPrice.Caption & " [" & Format(grdPckg.Text) & "]"
        frmPckgPrice.Show vbModal
        If gCHANGE = True Then
            grdPckg_Click
        End If
        
    Case 1:         'Item Pricing
        If grdPckg.RowData(grdPckg.row) <= 0 Then Exit Sub
        
        load frmPckgPrice1
        frmPckgPrice1.Tag = grdPckg.RowData(grdPckg.row)
        frmPckgPrice1.Caption = frmPckgPrice1.Caption & " [" & Format(grdPckg.Text) & "]"
        frmPckgPrice1.Show vbModal
        
    Case 3:         'POTF
        If grdPckg.RowData(grdPckg.row) <= 0 Then Exit Sub
        If lstDep.ListCount < 1 Then Exit Sub
        
        
        sale_curr = InputBox("Please enter the currency to create the price in.", "Create POTF Price", "")
        If Len(sale_curr) <> 3 Then
            MsgBox "Invalid length currency field entered", vbOKOnly, "Error"
            Exit Sub
        End If
        SetMousePointer vb6Hourglass

        For i = 1 To lstDep.ListCount - 1
            price_ok = "Y"
            ret_code = 1
            
            'Determine if a package price can be built for this currency on this date
            Set cmd = New ADODB.Command
            cmd.ActiveConnection = gDB
            cmd.CommandTimeout = 0
            cmd.CommandText = "usp_autoprice_package"
            cmd.Parameters.Append cmd.CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, 0, 0)
            cmd.Parameters.Append cmd.CreateParameter("@package_id", adInteger, adParamInput, , CInt(grdPckg.RowData(grdPckg.row)))
            cmd.Parameters.Append cmd.CreateParameter("@sale_curr", adVarChar, adParamInput, 50, UCase(sale_curr))
            cmd.Parameters.Append cmd.CreateParameter("@tour_date_from", 135, adParamInput, , CDate(Left(lstDep.List(i), InStr(lstDep.List(i), "(") - 1)))
            cmd.Parameters.Append cmd.CreateParameter("@tour_date_to", 135, adParamInput, , CDate(Left(lstDep.List(i), InStr(lstDep.List(i), "(") - 1)))
            cmd.Parameters.Append cmd.CreateParameter("@price_action", adVarChar, adParamInput, 50, "CREATE_PRICE")
            cmd.Parameters.Append cmd.CreateParameter("@ret_code", adInteger, adParamOutput, , 0)
            On Error Resume Next
            cmd.Execute
            For Each error In gDB.Errors
                MsgBox error.Description, vbOKOnly, "error"
                On Error GoTo 0
                'Exit Sub
            Next
            On Error GoTo 0
            ret_code = cmd(6).Value
            Set cmd = Nothing
            If (ret_code = 0) Then 'package price successful
                'Create the necessary contract(s) price for this tour for this currency on this date
                Set cmd = New ADODB.Command
                cmd.ActiveConnection = gDB
                cmd.CommandTimeout = 0
                cmd.CommandText = "usp_autoprice_contract_OA"
                cmd.Parameters.Append cmd.CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, 0, 0)
                cmd.Parameters.Append cmd.CreateParameter("@package_id", adInteger, adParamInput, , CInt(grdPckg.RowData(grdPckg.row)))
                cmd.Parameters.Append cmd.CreateParameter("@sale_curr", adVarChar, adParamInput, 50, UCase(sale_curr))
                cmd.Parameters.Append cmd.CreateParameter("@tour_date_from", 135, adParamInput, , CDate(Left(lstDep.List(i), InStr(lstDep.List(i), "(") - 1)))
                cmd.Parameters.Append cmd.CreateParameter("@tour_date_to", 135, adParamInput, , CDate(Left(lstDep.List(i), InStr(lstDep.List(i), "(") - 1)))
                cmd.Parameters.Append cmd.CreateParameter("@price_action", adVarChar, adParamInput, 50, "CREATE_PRICE")
                cmd.Parameters.Append cmd.CreateParameter("@ret_code", adInteger, adParamOutput, , 1)
                On Error Resume Next
                cmd.Execute
                For Each error In gDB.Errors
                    If error.Number <> 265946 Then 'ignore nulls warning message
                        MsgBox error.Description, vbOKOnly, "error"
                    End If
                Next
                On Error GoTo 0
                ret_code = cmd(6).Value
                Set cmd = Nothing
            Else
                price_ok = "N"
                MsgBox "Failed to create the required Package Pricing for Package " & grdPckg.RowData(grdPckg.row) & ": " & lstDep.List(i) & " in " & UCase(sale_curr) & ".", vbOKOnly, "Warning"
            End If
        Next i
        
        SetMousePointer smp
        If price_ok = "Y" Then
            MsgBox "Pricing was successfully created for both Packages and Contracts for Package " & grdPckg.RowData(grdPckg.row) & ": " & Format(grdPckg.Text) & " in " & UCase(sale_curr) & ".", vbOKOnly, "Success"
            grdPckg_Click
        End If
        
    End Select
    
End Sub

Private Sub rptmnu_Click(Index As Integer)
Dim frmTxt$
Dim frmGrpTxt$
Dim sort() As String
Dim subfrmTxt() As String
Dim param() As String
Dim rptTitle As String
Dim rptName As String
Dim smp As VB6MousePointer

    smp = GetMousePointer
    
    Select Case Index
    Case 0:
        load frmRpt1
        frmRpt1.Tag = Me.Tag
        frmRpt1.btnsel(0).Tag = 0
        frmRpt1.Show vbModal
    Case 2: 'package
        load frmRptCon
        frmRptCon.Tag = grdPckg.TextMatrix(grdPckg.row, 1)
        frmRptCon.lbl(1).Tag = grdPckg.RowData(grdPckg.row)  'package id
        frmRptCon.lbl(0).Tag = 1
        frmRptCon.lbl(1).Caption = grdPckg.TextMatrix(grdPckg.row, 2)
        frmRptCon.Caption = "Package " & frmRptCon.Caption
        frmRptCon.Show vbModal
        
    Case 3: 'Package Info
        load frmRptPckgDef
        frmRptPckgDef.Tag = Me.Tag
        frmRptPckgDef.Show vbModal
        
    Case 4: 'Missing Costs
        frmTxt$ = ""
        frmGrpTxt = ""
        ReDim sort(0)
        ReDim subfrmTxt(0)
        ReDim param(1)
        param(1) = grdPckg.RowData(grdPckg.row)
        
        rptTitle = "Missing Contract Costs"
        rptName = gRPTDIR & "contract_missing_costs.rpt"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    
    'Option has been disabled as of 9 March 2005
    Case 6:    'Reload summary grouping tables
        SetMousePointer vb6Hourglass
        gDB.Execute "exec usp_WH_LoadProductGroupings"
        SetMousePointer smp
        MsgBox "Summary table loaded successfully.", vbInformation, GetAppTitle
    
    Case 7: 'Package Summary and Pricing Info
        If CLng(grdPckg.RowData(grdPckg.row)) > 0 Then
            frmTxt$ = ""
            frmGrpTxt = ""
            ReDim sort(0)
            ReDim subfrmTxt(0)
            ReDim param(1)
            param(1) = grdPckg.RowData(grdPckg.row)
            rptTitle = "Package Summary and Pricing Info"
            rptName = gRPTDIR & "webtourinformation.rpt"
            Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
        Else
            Call MsgBox("Package must be opened prior to running report.", vbExclamation, GetAppTitle)
        End If
    
    Case 8: 'CMS Pricing Info
        If CLng(grdPckg.RowData(grdPckg.row)) > 0 Then
            frmTxt$ = ""
            frmGrpTxt = ""
            ReDim sort(0)
            ReDim subfrmTxt(0)
            ReDim param(1)
            param(1) = grdPckg.RowData(grdPckg.row)
            rptTitle = "CMS Pricing Info"
            rptName = gRPTDIR & "pckg_price_cms.rpt"
            Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
        Else
            Call MsgBox("Package must be opened prior to running report.", vbExclamation, GetAppTitle)
        End If
    End Select
    
    SetMousePointer smp
    
End Sub

Private Sub srtmnu_Click(Index As Integer)
Dim i As Integer
   
    For i = 0 To 4
        If srtmnu(i).checked Then
            srtmnu(i).checked = False
            Exit For
        End If
    Next i

    srtmnu(Index).checked = True
    'load travel leaders
    Call LoadPackage(saveFindTxt)
    Call grdPckg_Click
    
End Sub
Private Sub trvDetail_BeforeLabelEdit(Cancel As Integer)
    Cancel = True
End Sub

Private Sub trvDetail_Collapse(ByVal Node As MSComctlLib.Node)
    Node.Image = 2
End Sub
Private Sub trvDetail_DblClick()
    On Error Resume Next
    If trvDetail.SelectedItem Is Nothing Then Exit Sub
    If grdPckg.TextMatrix(grdPckg.row, 4) = "On Sale" Or grdPckg.TextMatrix(grdPckg.row, 4) = "Internal Sale Only" Then
        mnu(3).enabled = False
        Exit Sub
    Else
        mnu(3).enabled = prvModify
    End If
    If Val(trvDetail.SelectedItem.Tag) > 0 And mnu(3).enabled = True Then
        Call daymnu_Click(2)
    ElseIf Left(trvDetail.SelectedItem.Key, 4) = "itin" Then
        Call optmnu_Click(7)
    End If
End Sub
Private Sub trvDetail_Expand(ByVal Node As MSComctlLib.Node)
    Node.Image = 1
End Sub

Private Sub trvDetail_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    'ph mod1533 23.06.2003 Set control and mouse button states for selecting multiple items
    ctrlState = False
    leftButtonState = False
    If Shift = vbCtrlMask Then ctrlState = True
    If Button = vbLeftButton Then leftButtonState = True
End Sub

Private Sub trvDetail_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    txtDetail.Visible = False
End Sub
Private Sub trvDetail_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
Dim i As Integer

    If trvDetail.SelectedItem Is Nothing Then Exit Sub
    If Button = vbRightButton Then
        If Val(trvDetail.SelectedItem.Tag) > 0 Or InStr(trvDetail.SelectedItem.Key, "itin") > 0 Or Left(trvDetail.SelectedItem.Tag, 3) = "sub" Then
            txtDetail.width = 5000
            txtDetail.Left = X + trvDetail.Left
            txtDetail.height = 5800
            If trvDetail.Top + Y + txtDetail.height > trvDetail.Top + trvDetail.height Then
                txtDetail.Top = trvDetail.Top + Y - txtDetail.height + 100
            Else
                txtDetail.Top = trvDetail.Top + Y
            End If
            If txtDetail.Top < 10 Then
                txtDetail.Top = 15
            End If
            txtDetail.Visible = True
        End If
    End If
    
End Sub
Private Sub trvDetail_NodeClick(ByVal Node As MSComctlLib.Node)
Dim txtSQL$, itin$
Dim i As Integer
    
    If InStr(Node.Key, "itin") > 0 Then
        itin$ = Split(Node.Key, "::")(1)
    Else
        itin$ = ""
    End If

    If Val(Node.Tag) > 0 Then
        txtDetail.Text = "Day of Service: " & item_id(Val(Node.Tag)).start_day
        txtDetail.Text = txtDetail.Text & vbCrLf & "# Day(s)/Night(s): " & item_id(Val(Node.Tag)).no_days
        If InStr(item_id(Val(Node.Tag)).start_time, ":") > 0 Then
            txtDetail.Text = txtDetail.Text & vbCrLf & "Time of Service: " & Format(item_id(Val(Node.Tag)).start_time, "hh:mm:ss")
        End If
        
        Select Case item_id(Val(Node.Tag)).item_type
        Case "R":
            txtDetail.Text = txtDetail.Text & vbCrLf & "Required Item {Included in Package Price}"
        Case "O":
            txtDetail.Text = txtDetail.Text & vbCrLf & "Optional Item {Not Included in Package Price}"
        Case "D":
            txtDetail.Text = txtDetail.Text & vbCrLf & "Default Optional Item {Included in Package Price}"
        Case "S":
            txtDetail.Text = txtDetail.Text & vbCrLf & "Mandatory Item {Not Included in Package Price}"
        Case "A":
            txtDetail.Text = txtDetail.Text & vbCrLf & "Additional Item {Included in Package Price.  Not Included in Reservations}"
        Case "L":
            txtDetail.Text = txtDetail.Text & vbCrLf & "Land Supplement {Not Included in Package Price.  Included with Land Only Reservations}"
        Case "F":
            txtDetail.Text = txtDetail.Text & vbCrLf & "Air Supplement {Not Included in Package Price.  Included with Land & Air Reservations}"
        End Select
        
        If item_id(Val(Node.Tag)).start_date > CDate("1 JAN 1900") Then
            txtDetail.Text = txtDetail.Text & vbCrLf & "Date Range: " & Format(item_id(Val(Node.Tag)).start_date, gDateFmt) & " - " & Format(item_id(Val(Node.Tag)).end_date, gDateFmt)
        End If
        txtDetail.Text = txtDetail.Text & vbCrLf & "Days Of Week: " & item_id(Val(Node.Tag)).dow
        
        Select Case item_id(Val(Node.Tag)).supplier_type
        Case 0:     'Sub-Package
            txtDetail.Text = txtDetail.Text & vbCrLf & "Service Type: Sub-Package"
            If item_id(Val(Node.Tag)).contract_id > 0 Then
                txtSQL$ = "SELECT pckg_description, package_id FROM package_header WHERE package_id = " & item_id(Val(Node.Tag)).contract_id
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    txtDetail.Text = txtDetail.Text & vbCrLf & "Package: #" & RECSET(0)("package_id") & " - " & RECSET(0)("pckg_description")
                End If
            End If
            
        Case 1:     'Hotel
            If item_id(Val(Node.Tag)).contract_id > 0 Then
                txtSQL$ = "SELECT A.description, contract.description AS contract_desc, name, B.description AS cat1, C.description AS cat2 FROM lookup AS A, contract, supplier, lookup AS B, lookup AS C WHERE A.type = 'CONTRACT TYPE' AND A.id = " & item_id(Val(Node.Tag)).supplier_type & " AND contract_id = " & item_id(Val(Node.Tag)).contract_id & " AND supplier_id = " & item_id(Val(Node.Tag)).supplier_id & " AND B.id = " & item_id(Val(Node.Tag)).room_type_id & " AND B.type = 'HOTEL CATEGORY' AND C.id = " & item_id(Val(Node.Tag)).code1 & " AND C.type = 'BOARD ARRANGEMENT'"
            Else
                txtSQL$ = "SELECT A.description, name, B.description AS cat1, C.description AS cat2 FROM lookup AS A, supplier, lookup AS B, lookup AS C WHERE A.type = 'CONTRACT TYPE' AND A.id = " & item_id(Val(Node.Tag)).supplier_type & " AND supplier_id = " & item_id(Val(Node.Tag)).supplier_id & " AND B.id = " & item_id(Val(Node.Tag)).room_type_id & " AND B.type = 'HOTEL CATEGORY' AND C.id = " & item_id(Val(Node.Tag)).code1 & " AND C.type = 'BOARD ARRANGEMENT'"
            End If
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                txtDetail.Text = txtDetail.Text & vbCrLf & "Service Type: " & Trim(RECSET(0)("description"))
                If item_id(Val(Node.Tag)).contract_id > 0 Then
                    txtDetail.Text = txtDetail.Text & vbCrLf & "Contract: #" & item_id(Val(Node.Tag)).contract_id & " " & Trim(RECSET(0)("contract_desc"))
                End If
                txtDetail.Text = txtDetail.Text & vbCrLf & "Supplier: #" & item_id(Val(Node.Tag)).supplier_id & " " & Trim(RECSET(0)("name"))
                txtDetail.Text = txtDetail.Text & vbCrLf & "Category 1: " & Trim(RECSET(0)("cat1"))
                txtDetail.Text = txtDetail.Text & vbCrLf & "Category 2: " & Trim(RECSET(0)("cat2"))
            End If

        Case 2:     'Transfer
            If item_id(Val(Node.Tag)).contract_id > 0 Then
                txtSQL$ = "SELECT A.description, contract.description AS contract_desc, name, B.description AS pickup FROM lookup AS A, contract, supplier, lookup AS B WHERE A.type = 'CONTRACT TYPE' AND A.id = " & item_id(Val(Node.Tag)).supplier_type & " AND contract_id = " & item_id(Val(Node.Tag)).contract_id & " AND supplier_id = " & item_id(Val(Node.Tag)).supplier_id & " AND B.id = " & item_id(Val(Node.Tag)).room_type_id & " AND B.type = 'TRANSFER CATEGORY'"
            Else
                txtSQL$ = "SELECT A.description, name, B.description AS pickup FROM lookup AS A, supplier, lookup AS B WHERE A.type = 'CONTRACT TYPE' AND A.id = " & item_id(Val(Node.Tag)).supplier_type & " AND supplier_id = " & item_id(Val(Node.Tag)).supplier_id & " AND B.id = " & item_id(Val(Node.Tag)).room_type_id & " AND B.type = 'TRANSFER CATEGORY'"
            End If
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                txtDetail.Text = txtDetail.Text & vbCrLf & "Service Type: " & Trim(RECSET(0)("description"))
                If item_id(Val(Node.Tag)).contract_id > 0 Then
                    txtDetail.Text = txtDetail.Text & vbCrLf & "Contract: #" & item_id(Val(Node.Tag)).contract_id & " " & Trim(RECSET(0)("contract_desc"))
                End If
                txtDetail.Text = txtDetail.Text & vbCrLf & "Supplier: #" & item_id(Val(Node.Tag)).supplier_id & " " & Trim(RECSET(0)("name"))
                txtDetail.Text = txtDetail.Text & vbCrLf & "Category 1: " & Trim(RECSET(0)("pickup"))
            End If
            
        Case 3:     'Guide
            If item_id(Val(Node.Tag)).contract_id > 0 Then
                txtSQL$ = "SELECT A.description, contract.description AS contract_desc, name, B.description AS cat1 FROM lookup AS A, contract, supplier, lookup AS B WHERE A.type = 'CONTRACT TYPE' AND A.id = " & item_id(Val(Node.Tag)).supplier_type & " AND contract_id = " & item_id(Val(Node.Tag)).contract_id & " AND supplier_id = " & item_id(Val(Node.Tag)).supplier_id & " AND B.id = " & item_id(Val(Node.Tag)).room_type_id & " AND B.type = 'GUIDE CATEGORY'"
            Else
                txtSQL$ = "SELECT A.description, name, B.description AS cat1 FROM lookup AS A, supplier, lookup AS B WHERE A.type = 'CONTRACT TYPE' AND A.id = " & item_id(Val(Node.Tag)).supplier_type & " AND supplier_id = " & item_id(Val(Node.Tag)).supplier_id & " AND B.id = " & item_id(Val(Node.Tag)).room_type_id & " AND B.type = 'GUIDE CATEGORY'"
            End If
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                txtDetail.Text = txtDetail.Text & vbCrLf & "Service Type: " & Trim(RECSET(0)("description"))
                If item_id(Val(Node.Tag)).contract_id > 0 Then
                    txtDetail.Text = txtDetail.Text & vbCrLf & "Contract: #" & item_id(Val(Node.Tag)).contract_id & " " & Trim(RECSET(0)("contract_desc"))
                End If
                txtDetail.Text = txtDetail.Text & vbCrLf & "Supplier: #" & item_id(Val(Node.Tag)).supplier_id & " " & Trim(RECSET(0)("name"))
                txtDetail.Text = txtDetail.Text & vbCrLf & "Category 1: " & Trim(RECSET(0)("cat1"))
            End If

        Case 4:     'Bus
            If item_id(Val(Node.Tag)).contract_id > 0 Then
                txtSQL$ = "SELECT A.description, contract.description AS contract_desc, name, B.description AS cat1 FROM lookup AS A, contract, supplier, lookup AS B WHERE A.type = 'CONTRACT TYPE' AND A.id = " & item_id(Val(Node.Tag)).supplier_type & " AND contract_id = " & item_id(Val(Node.Tag)).contract_id & " AND supplier_id = " & item_id(Val(Node.Tag)).supplier_id & " AND B.id = " & item_id(Val(Node.Tag)).room_type_id & " AND B.type = 'BUS CATEGORY'"
            Else
                txtSQL$ = "SELECT A.description, name, B.description AS cat1 FROM lookup AS A, supplier, lookup AS B WHERE A.type = 'CONTRACT TYPE' AND A.id = " & item_id(Val(Node.Tag)).supplier_type & " AND supplier_id = " & item_id(Val(Node.Tag)).supplier_id & " AND B.id = " & item_id(Val(Node.Tag)).room_type_id & " AND B.type = 'BUS CATEGORY'"
            End If
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                txtDetail.Text = txtDetail.Text & vbCrLf & "Service Type: " & Trim(RECSET(0)("description"))
                If item_id(Val(Node.Tag)).contract_id > 0 Then
                    txtDetail.Text = txtDetail.Text & vbCrLf & "Contract: #" & item_id(Val(Node.Tag)).contract_id & " " & Trim(RECSET(0)("contract_desc"))
                End If
                txtDetail.Text = txtDetail.Text & vbCrLf & "Supplier: #" & item_id(Val(Node.Tag)).supplier_id & " " & Trim(RECSET(0)("name"))
                txtDetail.Text = txtDetail.Text & vbCrLf & "Category 1: " & Trim(RECSET(0)("cat1"))
            End If
                
        Case 5:     'Misc
            If item_id(Val(Node.Tag)).contract_id > 0 Then
                txtSQL$ = "SELECT A.description, contract.description AS contract_desc, name, B.description AS cat1 FROM lookup AS A, contract, supplier, lookup AS B WHERE A.type = 'CONTRACT TYPE' AND A.id = " & item_id(Val(Node.Tag)).supplier_type & " AND contract_id = " & item_id(Val(Node.Tag)).contract_id & " AND supplier_id = " & item_id(Val(Node.Tag)).supplier_id & " AND B.id = " & item_id(Val(Node.Tag)).room_type_id & " AND B.type = 'MISC CATEGORY'"
            Else
                txtSQL$ = "SELECT A.description, name, B.description AS cat1 FROM lookup AS A, supplier, lookup AS B WHERE A.type = 'CONTRACT TYPE' AND A.id = " & item_id(Val(Node.Tag)).supplier_type & " AND supplier_id = " & item_id(Val(Node.Tag)).supplier_id & " AND B.id = " & item_id(Val(Node.Tag)).room_type_id & " AND B.type = 'MISC CATEGORY'"
            End If
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                txtDetail.Text = txtDetail.Text & vbCrLf & "Service Type: " & Trim(RECSET(0)("description"))
                If item_id(Val(Node.Tag)).contract_id > 0 Then
                    txtDetail.Text = txtDetail.Text & vbCrLf & "Contract: #" & item_id(Val(Node.Tag)).contract_id & " " & Trim(RECSET(0)("contract_desc"))
                End If
                txtDetail.Text = txtDetail.Text & vbCrLf & "Supplier: #" & item_id(Val(Node.Tag)).supplier_id & " " & Trim(RECSET(0)("name"))
                txtDetail.Text = txtDetail.Text & vbCrLf & "Category 1: " & Trim(RECSET(0)("cat1"))
            End If

        Case 6:     'Misc
            If item_id(Val(Node.Tag)).contract_id > 0 Then
                txtSQL$ = "SELECT A.description, contract.description AS contract_desc, name, B.description AS cat1 FROM lookup AS A, contract, supplier, lookup AS B WHERE A.type = 'CONTRACT TYPE' AND A.id = " & item_id(Val(Node.Tag)).supplier_type & " AND contract_id = " & item_id(Val(Node.Tag)).contract_id & " AND supplier_id = " & item_id(Val(Node.Tag)).supplier_id & " AND B.id = " & item_id(Val(Node.Tag)).room_type_id & " AND B.type = 'RAIL CATEGORY'"
            Else
                txtSQL$ = "SELECT A.description, name, B.description AS cat1 FROM lookup AS A, supplier, lookup AS B WHERE A.type = 'CONTRACT TYPE' AND A.id = " & item_id(Val(Node.Tag)).supplier_type & " AND supplier_id = " & item_id(Val(Node.Tag)).supplier_id & " AND B.id = " & item_id(Val(Node.Tag)).room_type_id & " AND B.type = 'RAIL CATEGORY'"
            End If
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                txtDetail.Text = txtDetail.Text & vbCrLf & "Service Type: " & Trim(RECSET(0)("description"))
                If item_id(Val(Node.Tag)).contract_id > 0 Then
                    txtDetail.Text = txtDetail.Text & vbCrLf & "Contract: #" & item_id(Val(Node.Tag)).contract_id & " " & Trim(RECSET(0)("contract_desc"))
                End If
                txtDetail.Text = txtDetail.Text & vbCrLf & "Supplier: #" & item_id(Val(Node.Tag)).supplier_id & " " & Trim(RECSET(0)("name"))
                txtDetail.Text = txtDetail.Text & vbCrLf & "Category 1: " & Trim(RECSET(0)("cat1"))
            End If
            
        'ph Mod1292 24.03.05 Make Foreign Operator show Supplier or Contract.
        Case 8:     'Foreign Op
            If item_id(Val(Node.Tag)).contract_id > 0 Then
                txtSQL$ = "SELECT A.description, contract.description AS contract_desc, name FROM lookup AS A, contract, supplier WHERE A.type = 'CONTRACT TYPE' AND A.id = " & item_id(Val(Node.Tag)).supplier_type & " AND contract_id = " & item_id(Val(Node.Tag)).contract_id & " AND supplier_id = " & item_id(Val(Node.Tag)).supplier_id
            Else
                txtSQL$ = "SELECT A.description, name FROM lookup AS A, supplier WHERE A.type = 'CONTRACT TYPE' AND A.id = " & item_id(Val(Node.Tag)).supplier_type & " AND supplier_id = " & item_id(Val(Node.Tag)).supplier_id
            End If
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                txtDetail.Text = txtDetail.Text & vbCrLf & "Service Type: " & Trim(RECSET(0)("description"))
                If item_id(Val(Node.Tag)).contract_id > 0 Then
                    txtDetail.Text = txtDetail.Text & vbCrLf & "Contract: #" & item_id(Val(Node.Tag)).contract_id & " " & Trim(RECSET(0)("contract_desc"))
                End If
                txtDetail.Text = txtDetail.Text & vbCrLf & "Supplier: #" & item_id(Val(Node.Tag)).supplier_id & " " & Trim(RECSET(0)("name"))
            End If
            
        Case 9:     'Air
        
        Case 10:    'Cruise
            If item_id(Val(Node.Tag)).contract_id > 0 Then
                txtSQL$ = "SELECT A.description, contract.description AS contract_desc, name, B.description AS cat1, C.description AS cat2 FROM lookup AS A, contract, supplier, lookup AS B, lookup AS C WHERE A.type = 'CONTRACT TYPE' AND A.id = " & item_id(Val(Node.Tag)).supplier_type & " AND contract_id = " & item_id(Val(Node.Tag)).contract_id & " AND supplier_id = " & item_id(Val(Node.Tag)).supplier_id & " AND B.id = " & item_id(Val(Node.Tag)).room_type_id & " AND B.type = 'CRUISE CATEGORY' AND C.id = " & item_id(Val(Node.Tag)).code1 & " AND C.type = 'BOARD ARRANGEMENT'"
            Else
                txtSQL$ = "SELECT A.description, name, B.description AS cat1, C.description AS cat2 FROM lookup AS A, supplier, lookup AS B, lookup AS C WHERE A.type = 'CONTRACT TYPE' AND A.id = " & item_id(Val(Node.Tag)).supplier_type & " AND supplier_id = " & item_id(Val(Node.Tag)).supplier_id & " AND B.id = " & item_id(Val(Node.Tag)).room_type_id & " AND B.type = 'CRUISE CATEGORY' AND C.id = " & item_id(Val(Node.Tag)).code1 & " AND C.type = 'BOARD ARRANGEMENT'"
            End If
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                txtDetail.Text = txtDetail.Text & vbCrLf & "Service Type: " & Trim(RECSET(0)("description"))
                If item_id(Val(Node.Tag)).contract_id > 0 Then
                    txtDetail.Text = txtDetail.Text & vbCrLf & "Contract: #" & item_id(Val(Node.Tag)).contract_id & " " & Trim(RECSET(0)("contract_desc"))
                End If
                txtDetail.Text = txtDetail.Text & vbCrLf & "Supplier: #" & item_id(Val(Node.Tag)).supplier_id & " " & Trim(RECSET(0)("name"))
                txtDetail.Text = txtDetail.Text & vbCrLf & "Category 1: " & Trim(RECSET(0)("cat1"))
                txtDetail.Text = txtDetail.Text & vbCrLf & "Category 2: " & Trim(RECSET(0)("cat2"))
            End If
        
        Case 12:    'Rail
            If item_id(Val(Node.Tag)).contract_id > 0 Then
                txtSQL$ = "SELECT A.description, contract.description AS contract_desc, name, B.description AS cat1, C.description AS cat2 FROM lookup AS A, contract, supplier, lookup AS B, lookup AS C WHERE A.type = 'CONTRACT TYPE' AND A.id = " & item_id(Val(Node.Tag)).supplier_type & " AND contract_id = " & item_id(Val(Node.Tag)).contract_id & " AND supplier_id = " & item_id(Val(Node.Tag)).supplier_id & " AND B.id = " & item_id(Val(Node.Tag)).room_type_id & " AND B.type = 'RAIL CATEGORY' AND C.id = " & item_id(Val(Node.Tag)).code1 & " AND C.type = 'MEAL ARRANGEMENT'"
            Else
                txtSQL$ = "SELECT A.description, name, B.description AS cat1, C.description AS cat2 FROM lookup AS A, supplier, lookup AS B, lookup AS C WHERE A.type = 'CONTRACT TYPE' AND A.id = " & item_id(Val(Node.Tag)).supplier_type & " AND supplier_id = " & item_id(Val(Node.Tag)).supplier_id & " AND B.id = " & item_id(Val(Node.Tag)).room_type_id & " AND B.type = 'RAIL CATEGORY' AND C.id = " & item_id(Val(Node.Tag)).code1 & " AND C.type = 'MEAL ARRANGEMENT'"
            End If
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                txtDetail.Text = txtDetail.Text & vbCrLf & "Service Type: " & Trim(RECSET(0)("description"))
                If item_id(Val(Node.Tag)).contract_id > 0 Then
                    txtDetail.Text = txtDetail.Text & vbCrLf & "Contract: #" & item_id(Val(Node.Tag)).contract_id & " " & Trim(RECSET(0)("contract_desc"))
                End If
                txtDetail.Text = txtDetail.Text & vbCrLf & "Supplier: #" & item_id(Val(Node.Tag)).supplier_id & " " & Trim(RECSET(0)("name"))
                txtDetail.Text = txtDetail.Text & vbCrLf & "Category 1: " & Trim(RECSET(0)("cat1"))
                txtDetail.Text = txtDetail.Text & vbCrLf & "Category 2: " & Trim(RECSET(0)("cat2"))
            End If

        End Select
            
        If Len(Trim(item_id(Val(Node.Tag)).comments)) > 0 Then
            txtDetail.Text = txtDetail.Text & vbCrLf & "Invoice Comments: " & Trim(item_id(Val(Node.Tag)).comments)
        End If
        If Len(Trim(item_id(Val(Node.Tag)).comments2)) > 0 Then
            txtDetail.Text = txtDetail.Text & vbCrLf & "Voucher Comments: " & Trim(item_id(Val(Node.Tag)).comments2)
        End If
        If Len(Trim(item_id(Val(Node.Tag)).address)) > 0 Then
            txtDetail.Text = txtDetail.Text & vbCrLf & "Service Address: " & Trim(item_id(Val(Node.Tag)).address)
        End If
        If Len(Trim(item_id(Val(Node.Tag)).layout_desc)) > 0 Then
            txtDetail.Text = txtDetail.Text & vbCrLf & "Resource Desc: " & Trim(item_id(Val(Node.Tag)).layout_desc)
        End If
        
        txtDetail.Text = txtDetail.Text & vbCrLf & "Allotment: " & item_id(Val(Node.Tag)).pool_code
        
        ' DC-MOD 2013-05-27 #1568 Add city
        If Len(Trim(item_id(Val(Node.Tag)).city_id)) > 0 Then
            txtSQL$ = "select distinct ltrim(rtrim(city_name)) + ', ' + ltrim(rtrim(country_name)) as city_name from city ci "
            txtSQL$ = txtSQL$ & "inner join country co on co.country_id = ci.country_id WHERE ci.city_id = " & Trim(item_id(Val(Node.Tag)).city_id)
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                txtDetail.Text = txtDetail.Text & vbCrLf & "City: " & Trim(Format(RECSET(0)("city_name")))
            End If
        End If
        ' END
        
        'ph mod1759 20.05.2005 Add Office & Department details.
        txtSQL$ = "SELECT office_name FROM office WHERE office_id = " & item_id(Val(Node.Tag)).office_id
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            txtDetail.Text = txtDetail.Text & vbCrLf & "Office: " & RECSET(0)("office_name")
        End If
        txtSQL$ = "SELECT department FROM department WHERE department_id = " & item_id(Val(Node.Tag)).department_id
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            txtDetail.Text = txtDetail.Text & vbCrLf & "Department: " & RECSET(0)("department")
        End If
   
        If item_id(Val(Node.Tag)).consolidate = 1 Then
            txtDetail.Text = txtDetail.Text & vbCrLf & "Consolidate Multiple Values: Yes"
        Else
            txtDetail.Text = txtDetail.Text & vbCrLf & "Consolidate Multiple Values: No"
        End If
        If item_id(Val(Node.Tag)).invoice = 1 Then
            txtDetail.Text = txtDetail.Text & vbCrLf & "Print on Invoice: Yes"
        Else
            txtDetail.Text = txtDetail.Text & vbCrLf & "Print on Invoice: No"
        End If
        If item_id(Val(Node.Tag)).voucher = 1 Then
            txtDetail.Text = txtDetail.Text & vbCrLf & "Print Voucher: Yes"
        Else
            txtDetail.Text = txtDetail.Text & vbCrLf & "Print Voucher: No"
        End If
        If item_id(Val(Node.Tag)).voucher = 2 Then
            txtDetail.Text = txtDetail.Text & vbCrLf & "Tour Voucher: Yes"
        Else
            txtDetail.Text = txtDetail.Text & vbCrLf & "Tour Voucher: No"
        End If
        If item_id(Val(Node.Tag)).use_pckg_comm = 1 Then
            txtDetail.Text = txtDetail.Text & vbCrLf & "Use Package Commission: Yes"
        Else
            txtDetail.Text = txtDetail.Text & vbCrLf & "Use Package Commission: No"
        End If
        
        If item_id(Val(Node.Tag)).supplier_type = 9 Then
            txtDetail.Text = txtDetail.Text & vbCrLf & "Air Type: " & item_id(Val(Node.Tag)).air_type
            txtDetail.Text = txtDetail.Text & vbCrLf & "Class: " & item_id(Val(Node.Tag)).Class
            txtDetail.Text = txtDetail.Text & vbCrLf & "Flight #: " & item_id(Val(Node.Tag)).flight
            txtDetail.Text = txtDetail.Text & vbCrLf & "Link #: " & item_id(Val(Node.Tag)).link
        Else
            If InStr(1, item_id(Val(Node.Tag)).link, ".") = 0 Then
                txtDetail.Text = txtDetail.Text & vbCrLf & "Group/Link/Depend #: " & item_id(Val(Node.Tag)).link_group & " / " & item_id(Val(Node.Tag)).link & " / 0"
            Else
            txtDetail.Text = txtDetail.Text & vbCrLf & "Group/Link/Depend #: " & item_id(Val(Node.Tag)).link_group & " / " & Split(item_id(Val(Node.Tag)).link, ".")(0) & " / " & CInt(Split(Format(item_id(Val(Node.Tag)).link, "0.000"), ".")(1))
        End If
        End If
        txtDetail.Text = txtDetail.Text & vbCrLf & "Itinerary Code: " & item_id(Val(Node.Tag)).itin_ID
        txtDetail.Text = txtDetail.Text & vbCrLf & "Divisible Passengers: " & item_id(Val(Node.Tag)).div_pax
        txtDetail.Text = txtDetail.Text & vbCrLf & "Currency: " & item_id(Val(Node.Tag)).currency_code
        txtDetail.Text = txtDetail.Text & vbCrLf & "Estimated Cost: " & item_id(Val(Node.Tag)).est_cost
        txtDetail.Text = txtDetail.Text & vbCrLf & "Non-Comm/GST: " & item_id(Val(Node.Tag)).non_comm & " / " & item_id(Val(Node.Tag)).gst_tax
        
        ' DC-MOD 2013-05-27 #1568 Add optional text
        If Len(item_id(Val(Node.Tag)).link_text) > 0 Then
            txtDetail.Text = txtDetail.Text & vbCrLf & "*** Optional Text ***" & vbCrLf & Trim(item_id(Val(Node.Tag)).link_text)
        End If
        ' END
        
    ElseIf Left(Node.Tag, 3) = "sub" Then
        txtDetail.Text = "Day of Service: " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).start_day
        txtDetail.Text = txtDetail.Text & vbCrLf & "# Day(s)/Night(s): " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).no_days
        If InStr(sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).start_time, ":") > 0 Then
            ' DC-MOD 2013-05-27 #1568 Change time format "hh:mm:ss"
            txtDetail.Text = txtDetail.Text & vbCrLf & "Time of Service: " & Format(sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).start_time, "hh:mm:ss")
            ' END
        End If
        
        Select Case sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).item_type
        Case "R":
            txtDetail.Text = txtDetail.Text & vbCrLf & "Required Item {Included in Package Price}"
        Case "O":
            txtDetail.Text = txtDetail.Text & vbCrLf & "Optional Item {Not Included in Package Price}"
        Case "D":
            txtDetail.Text = txtDetail.Text & vbCrLf & "Default Optional Item {Included in Package Price}"
        Case "S":
            txtDetail.Text = txtDetail.Text & vbCrLf & "Mandatory Item {Not Included in Package Price}"
        Case "A":
            txtDetail.Text = txtDetail.Text & vbCrLf & "Additional Item {Included in Package Price.  Not Included in Reservations}"
        Case "L":
            txtDetail.Text = txtDetail.Text & vbCrLf & "Land Supplement {Not Included in Package Price.  Included with Land Only Reservations}"
        Case "F":
            txtDetail.Text = txtDetail.Text & vbCrLf & "Air Supplement {Not Included in Package Price.  Included with Land & Air Reservations}"
        End Select
        
        If sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).start_date > CDate("1 JAN 1900") Then
            txtDetail.Text = txtDetail.Text & vbCrLf & "Date Range: " & Format(sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).start_date, gDateFmt) & " - " & Format(sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).end_date, gDateFmt)
        End If
        txtDetail.Text = txtDetail.Text & vbCrLf & "Days Of Week: " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).dow
        
        Select Case sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_type
        Case 0:     'Sub-Package
            txtDetail.Text = txtDetail.Text & vbCrLf & "Service Type: Sub-Package"
            If sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id > 0 Then
                txtSQL$ = "SELECT pckg_description FROM package_header WHERE package_id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    txtDetail.Text = txtDetail.Text & vbCrLf & "Package: " & RECSET(0)("pckg_description")
                End If
            End If
            
        Case 1:     'Hotel
            If sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id > 0 Then
                txtSQL$ = "SELECT A.description, contract.description AS contract_desc, name, B.description AS cat1, C.description AS cat2 FROM lookup AS A, contract, supplier, lookup AS B, lookup AS C WHERE A.type = 'CONTRACT TYPE' AND A.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_type & " AND contract_id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id & " AND supplier_id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_id & " AND B.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).room_type_id & " AND B.type = 'HOTEL CATEGORY' AND C.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).code1 & " AND C.type = 'BOARD ARRANGEMENT'"
            Else
                txtSQL$ = "SELECT A.description, name, B.description AS cat1, C.description AS cat2 FROM lookup AS A, supplier, lookup AS B, lookup AS C WHERE A.type = 'CONTRACT TYPE' AND A.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_type & " AND supplier_id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_id & " AND B.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).room_type_id & " AND B.type = 'HOTEL CATEGORY' AND C.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).code1 & " AND C.type = 'BOARD ARRANGEMENT'"
            End If
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                txtDetail.Text = txtDetail.Text & vbCrLf & "Service Type: " & Trim(RECSET(0)("description"))
                If sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id > 0 Then
                    txtDetail.Text = txtDetail.Text & vbCrLf & "Contract: #" & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id & " " & Trim(RECSET(0)("contract_desc"))
                End If
                txtDetail.Text = txtDetail.Text & vbCrLf & "Supplier: #" & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_id & " " & Trim(RECSET(0)("name"))
                txtDetail.Text = txtDetail.Text & vbCrLf & "Category 1: " & Trim(RECSET(0)("cat1"))
                txtDetail.Text = txtDetail.Text & vbCrLf & "Category 2: " & Trim(RECSET(0)("cat2"))
            End If

        Case 2:     'Transfer
            If sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id > 0 Then
                txtSQL$ = "SELECT A.description, contract.description AS contract_desc, name, B.description AS pickup FROM lookup AS A, contract, supplier, lookup AS B WHERE A.type = 'CONTRACT TYPE' AND A.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_type & " AND contract_id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id & " AND supplier_id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_id & " AND B.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).room_type_id & " AND B.type = 'TRANSFER CATEGORY'"
            Else
                txtSQL$ = "SELECT A.description, name, B.description AS pickup FROM lookup AS A, supplier, lookup AS B WHERE A.type = 'CONTRACT TYPE' AND A.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_type & " AND supplier_id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_id & " AND B.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).room_type_id & " AND B.type = 'TRANSFER CATEGORY'"
            End If
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                txtDetail.Text = txtDetail.Text & vbCrLf & "Service Type: " & Trim(RECSET(0)("description"))
                If sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id > 0 Then
                    txtDetail.Text = txtDetail.Text & vbCrLf & "Contract: #" & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id & " " & Trim(RECSET(0)("contract_desc"))
                End If
                txtDetail.Text = txtDetail.Text & vbCrLf & "Supplier: #" & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_id & " " & Trim(RECSET(0)("name"))
                txtDetail.Text = txtDetail.Text & vbCrLf & "Category 1: " & Trim(RECSET(0)("pickup"))
            End If
            
        Case 3:     'Guide
            If sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id > 0 Then
                txtSQL$ = "SELECT A.description, contract.description AS contract_desc, name, B.description AS cat1 FROM lookup AS A, contract, supplier, lookup AS B WHERE A.type = 'CONTRACT TYPE' AND A.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_type & " AND contract_id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id & " AND supplier_id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_id & " AND B.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).room_type_id & " AND B.type = 'GUIDE CATEGORY'"
            Else
                txtSQL$ = "SELECT A.description, name, B.description AS cat1 FROM lookup AS A, supplier, lookup AS B WHERE A.type = 'CONTRACT TYPE' AND A.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_type & " AND supplier_id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_id & " AND B.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).room_type_id & " AND B.type = 'GUIDE CATEGORY'"
            End If
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                txtDetail.Text = txtDetail.Text & vbCrLf & "Service Type: " & Trim(RECSET(0)("description"))
                If sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id > 0 Then
                    txtDetail.Text = txtDetail.Text & vbCrLf & "Contract: #" & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id & " " & Trim(RECSET(0)("contract_desc"))
                End If
                txtDetail.Text = txtDetail.Text & vbCrLf & "Supplier: #" & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_id & " " & Trim(RECSET(0)("name"))
                txtDetail.Text = txtDetail.Text & vbCrLf & "Category 1: " & Trim(RECSET(0)("cat1"))
            End If

        Case 4:     'Bus
            If sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id > 0 Then
                txtSQL$ = "SELECT A.description, contract.description AS contract_desc, name, B.description AS cat1 FROM lookup AS A, contract, supplier, lookup AS B WHERE A.type = 'CONTRACT TYPE' AND A.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_type & " AND contract_id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id & " AND supplier_id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_id & " AND B.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).room_type_id & " AND B.type = 'BUS CATEGORY'"
            Else
                txtSQL$ = "SELECT A.description, name, B.description AS cat1 FROM lookup AS A, supplier, lookup AS B WHERE A.type = 'CONTRACT TYPE' AND A.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_type & " AND supplier_id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_id & " AND B.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).room_type_id & " AND B.type = 'BUS CATEGORY'"
            End If
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                txtDetail.Text = txtDetail.Text & vbCrLf & "Service Type: " & Trim(RECSET(0)("description"))
                If sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id > 0 Then
                    txtDetail.Text = txtDetail.Text & vbCrLf & "Contract: #" & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id & " " & Trim(RECSET(0)("contract_desc"))
                End If
                txtDetail.Text = txtDetail.Text & vbCrLf & "Supplier: #" & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_id & " " & Trim(RECSET(0)("name"))
                txtDetail.Text = txtDetail.Text & vbCrLf & "Category 1: " & Trim(RECSET(0)("cat1"))
            End If
                
        Case 5:     'Misc
            If sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id > 0 Then
                txtSQL$ = "SELECT A.description, contract.description AS contract_desc, name, B.description AS cat1 FROM lookup AS A, contract, supplier, lookup AS B WHERE A.type = 'CONTRACT TYPE' AND A.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_type & " AND contract_id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id & " AND supplier_id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_id & " AND B.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).room_type_id & " AND B.type = 'MISC CATEGORY'"
            Else
                txtSQL$ = "SELECT A.description, name, B.description AS cat1 FROM lookup AS A, supplier, lookup AS B WHERE A.type = 'CONTRACT TYPE' AND A.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_type & " AND supplier_id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_id & " AND B.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).room_type_id & " AND B.type = 'MISC CATEGORY'"
            End If
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                txtDetail.Text = txtDetail.Text & vbCrLf & "Service Type: " & Trim(RECSET(0)("description"))
                If sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id > 0 Then
                    txtDetail.Text = txtDetail.Text & vbCrLf & "Contract: #" & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id & " " & Trim(RECSET(0)("contract_desc"))
                End If
                txtDetail.Text = txtDetail.Text & vbCrLf & "Supplier: #" & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_id & " " & Trim(RECSET(0)("name"))
                txtDetail.Text = txtDetail.Text & vbCrLf & "Category 1: " & Trim(RECSET(0)("cat1"))
            End If

        Case 6:     'Misc
            If sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id > 0 Then
                txtSQL$ = "SELECT A.description, contract.description AS contract_desc, name, B.description AS cat1 FROM lookup AS A, contract, supplier, lookup AS B WHERE A.type = 'CONTRACT TYPE' AND A.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_type & " AND contract_id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id & " AND supplier_id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_id & " AND B.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).room_type_id & " AND B.type = 'RAIL CATEGORY'"
            Else
                txtSQL$ = "SELECT A.description, name, B.description AS cat1 FROM lookup AS A, supplier, lookup AS B WHERE A.type = 'CONTRACT TYPE' AND A.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_type & " AND supplier_id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_id & " AND B.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).room_type_id & " AND B.type = 'RAIL CATEGORY'"
            End If
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                txtDetail.Text = txtDetail.Text & vbCrLf & "Service Type: " & Trim(RECSET(0)("description"))
                If sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id > 0 Then
                    txtDetail.Text = txtDetail.Text & vbCrLf & "Contract: #" & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id & " " & Trim(RECSET(0)("contract_desc"))
                End If
                txtDetail.Text = txtDetail.Text & vbCrLf & "Supplier: #" & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_id & " " & Trim(RECSET(0)("name"))
                txtDetail.Text = txtDetail.Text & vbCrLf & "Category 1: " & Trim(RECSET(0)("cat1"))
            End If
        
        'ph Mod1292b 30.06.05 Make Foreign Operator show Supplier or Contract in subpackages.
        Case 8:     'Foreign Op
            If sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id > 0 Then
                txtSQL$ = "SELECT A.description, contract.description AS contract_desc, name FROM lookup AS A, contract, supplier WHERE A.type = 'CONTRACT TYPE' AND A.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_type & " AND contract_id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id & " AND supplier_id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_id
            Else
                txtSQL$ = "SELECT A.description, name FROM lookup AS A, supplier WHERE A.type = 'CONTRACT TYPE' AND A.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_type & " AND supplier_id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_id
            End If
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                txtDetail.Text = txtDetail.Text & vbCrLf & "Service Type: " & Trim(RECSET(0)("description"))
                If sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id > 0 Then
                    txtDetail.Text = txtDetail.Text & vbCrLf & "Contract: #" & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id & " " & Trim(RECSET(0)("contract_desc"))
                End If
                txtDetail.Text = txtDetail.Text & vbCrLf & "Supplier: #" & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_id & " " & Trim(RECSET(0)("name"))
            End If
      
        Case 10:    'Cruise
            If sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id > 0 Then
                txtSQL$ = "SELECT A.description, contract.description AS contract_desc, name, B.description AS cat1, C.description AS cat2 FROM lookup AS A, contract, supplier, lookup AS B, lookup AS C WHERE A.type = 'CONTRACT TYPE' AND A.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_type & " AND contract_id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id & " AND supplier_id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_id & " AND B.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).room_type_id & " AND B.type = 'CRUISE CATEGORY' AND C.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).code1 & " AND C.type = 'BOARD ARRANGEMENT'"
            Else
                txtSQL$ = "SELECT A.description, name, B.description AS cat1, C.description AS cat2 FROM lookup AS A, supplier, lookup AS B, lookup AS C WHERE A.type = 'CONTRACT TYPE' AND A.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_type & " AND supplier_id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_id & " AND B.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).room_type_id & " AND B.type = 'CRUISE CATEGORY' AND C.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).code1 & " AND C.type = 'BOARD ARRANGEMENT'"
            End If
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                txtDetail.Text = txtDetail.Text & vbCrLf & "Service Type: " & Trim(RECSET(0)("description"))
                If sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id > 0 Then
                    txtDetail.Text = txtDetail.Text & vbCrLf & "Contract: #" & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id & " " & Trim(RECSET(0)("contract_desc"))
                End If
                txtDetail.Text = txtDetail.Text & vbCrLf & "Supplier: #" & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_id & " " & Trim(RECSET(0)("name"))
                txtDetail.Text = txtDetail.Text & vbCrLf & "Category 1: " & Trim(RECSET(0)("cat1"))
                txtDetail.Text = txtDetail.Text & vbCrLf & "Category 2: " & Trim(RECSET(0)("cat2"))
            End If
        
        Case 12:    'Rail
            If sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id > 0 Then
                txtSQL$ = "SELECT A.description, contract.description AS contract_desc, name, B.description AS cat1, C.description AS cat2 FROM lookup AS A, contract, supplier, lookup AS B, lookup AS C WHERE A.type = 'CONTRACT TYPE' AND A.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_type & " AND contract_id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id & " AND supplier_id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_id & " AND B.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).room_type_id & " AND B.type = 'RAIL CATEGORY' AND C.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).code1 & " AND C.type = 'MEAL ARRANGEMENT'"
            Else
                txtSQL$ = "SELECT A.description, name, B.description AS cat1, C.description AS cat2 FROM lookup AS A, supplier, lookup AS B, lookup AS C WHERE A.type = 'CONTRACT TYPE' AND A.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_type & " AND supplier_id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_id & " AND B.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).room_type_id & " AND B.type = 'RAIL CATEGORY' AND C.id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).code1 & " AND C.type = 'MEAL ARRANGEMENT'"
            End If
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                txtDetail.Text = txtDetail.Text & vbCrLf & "Service Type: " & Trim(RECSET(0)("description"))
                If sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id > 0 Then
                    txtDetail.Text = txtDetail.Text & vbCrLf & "Contract: #" & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).contract_id & " " & Trim(RECSET(0)("contract_desc"))
                End If
                txtDetail.Text = txtDetail.Text & vbCrLf & "Supplier: #" & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_id & " " & Trim(RECSET(0)("name"))
                txtDetail.Text = txtDetail.Text & vbCrLf & "Category 1: " & Trim(RECSET(0)("cat1"))
                txtDetail.Text = txtDetail.Text & vbCrLf & "Category 2: " & Trim(RECSET(0)("cat2"))
            End If

        End Select
            
        If Len(Trim(sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).comments)) > 0 Then
            txtDetail.Text = txtDetail.Text & vbCrLf & "Invoice Comments: " & Trim(sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).comments)
        End If
        If Len(Trim(sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).comments2)) > 0 Then
            txtDetail.Text = txtDetail.Text & vbCrLf & "Voucher Comments: " & Trim(sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).comments2)
        End If
        If Len(Trim(sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).address)) > 0 Then
            txtDetail.Text = txtDetail.Text & vbCrLf & "Service Address: " & Trim(sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).address)
        End If
        If Len(Trim(sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).layout_desc)) > 0 Then
            txtDetail.Text = txtDetail.Text & vbCrLf & "Resource Desc: " & Trim(sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).layout_desc)
        End If
        
        txtDetail.Text = txtDetail.Text & vbCrLf & "Allotment: " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).pool_code
        
        ' DC-MOD 2013-05-27 #1568 Add city
        If Len(sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).city_id) > 0 Then
            txtSQL$ = "select distinct ltrim(rtrim(city_name)) + ', ' + ltrim(rtrim(country_name)) as city_name from city ci "
            txtSQL$ = txtSQL$ & "inner join country co on co.country_id = ci.country_id WHERE ci.city_id = " & Trim(sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).city_id)
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                txtDetail.Text = txtDetail.Text & vbCrLf & "City: " & Trim(Format(RECSET(0)("city_name")))
            End If
        End If
        ' END

        txtSQL$ = "SELECT office_name FROM office WHERE office_id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).office_id
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            txtDetail.Text = txtDetail.Text & vbCrLf & "Office: " & RECSET(0)("office_name")
        End If
        txtSQL$ = "SELECT department FROM department WHERE department_id = " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).department_id
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            txtDetail.Text = txtDetail.Text & vbCrLf & "Department: " & RECSET(0)("department")
        End If
        
        If sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).consolidate = 1 Then
            txtDetail.Text = txtDetail.Text & vbCrLf & "Consolidate Multiple Values: Yes"
        Else
            txtDetail.Text = txtDetail.Text & vbCrLf & "Consolidate Multiple Values: No"
        End If
        If sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).invoice = 1 Then
            txtDetail.Text = txtDetail.Text & vbCrLf & "Print on Invoice: Yes"
        Else
            txtDetail.Text = txtDetail.Text & vbCrLf & "Print on Invoice: No"
        End If
        If sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).voucher = 1 Then
            txtDetail.Text = txtDetail.Text & vbCrLf & "Print Voucher: Yes"
        Else
            txtDetail.Text = txtDetail.Text & vbCrLf & "Print Voucher: No"
        End If
        If sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).voucher = 2 Then
            txtDetail.Text = txtDetail.Text & vbCrLf & "Tour Voucher: Yes"
        Else
            txtDetail.Text = txtDetail.Text & vbCrLf & "Tour Voucher: No"
        End If
        If sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).use_pckg_comm = 1 Then
            txtDetail.Text = txtDetail.Text & vbCrLf & "Use Package Commission: Yes"
        Else
            txtDetail.Text = txtDetail.Text & vbCrLf & "Use Package Commission: No"
        End If
        
        If sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).supplier_type = 9 Then
            txtDetail.Text = txtDetail.Text & vbCrLf & "Air Type: " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).air_type
            txtDetail.Text = txtDetail.Text & vbCrLf & "Class: " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).Class
            txtDetail.Text = txtDetail.Text & vbCrLf & "Flight #: " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).flight
            txtDetail.Text = txtDetail.Text & vbCrLf & "Link #: " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).link
        Else
            If InStr(1, sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).link, ".") = 0 Then
                txtDetail.Text = txtDetail.Text & vbCrLf & "Group/Link/Depend #: " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).link_group & " / " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).link & " / 0"
            Else
                txtDetail.Text = txtDetail.Text & vbCrLf & "Group/Link/Depend #: " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).link_group & " / " & Split(sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).link, ".")(0) & " / " & CInt(Split(Format(sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).link, "0.000"), ".")(1))
            End If
        End If
        txtDetail.Text = txtDetail.Text & vbCrLf & "Itinerary Code: " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).itin_ID
        txtDetail.Text = txtDetail.Text & vbCrLf & "Divisible Passengers: " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).div_pax
        txtDetail.Text = txtDetail.Text & vbCrLf & "Currency: " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).currency_code
        txtDetail.Text = txtDetail.Text & vbCrLf & "Estimated Cost: " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).est_cost
        txtDetail.Text = txtDetail.Text & vbCrLf & "Non-Comm/GST: " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).non_comm & " / " & sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).gst_tax

        ' DC-MOD 2013-05-27 #1568 Add optional text
        If Len(sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).link_text) > 0 Then
            txtDetail.Text = txtDetail.Text & vbCrLf & "*** Optional Text ***" & vbCrLf & "Optional: " & Trim(sub_id(Val(Right(Node.Tag, Len(Node.Tag) - 3))).link_text)
        End If
        ' END

    ElseIf Len(itin) > 0 Then
        txtSQL$ = "SELECT city_name, description FROM itinerary_view WHERE itinerary_id = '" & itin$ & "' AND trip_id = 0"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            txtDetail.Text = "City: " & Trim(Format(RECSET(0)("city_name")))
            If Not IsNull(RECSET(0)("description")) Then
                txtDetail.Text = txtDetail.Text & vbCrLf & "Itinerary: " & RECSET(0)("description")
            End If
        End If
    End If
    
    'ph mod1533 23.06.2003 Select multiple layout items for deletion by holding ctrl key down
    If leftButtonState And ctrlState Then
        Node.checked = Not Node.checked
        If Node.checked Then
            Node.BackColor = vbHighlight
            Node.ForeColor = vbHighlightText
            Node.Text = Node.Text
        Else
            Node.BackColor = vbWindowBackground
            Node.ForeColor = arrLineColour(Node.Index)
            Node.Text = Node.Text
            Node.Selected = False
        End If
    Else
        For i = 1 To trvDetail.Nodes.count
            If trvDetail.Nodes(i).checked Then
                trvDetail.Nodes(i).checked = False
                trvDetail.Nodes(i).BackColor = vbWindowBackground
                trvDetail.Nodes(i).ForeColor = arrLineColour(i)
                trvDetail.Nodes(i).Text = trvDetail.Nodes(i).Text
            End If
        Next i
        Node.checked = True
        Node.BackColor = vbHighlight
        Node.ForeColor = vbHighlightText
        Node.Text = Node.Text
    End If
End Sub

