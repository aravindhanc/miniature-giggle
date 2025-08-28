VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmGenMisc 
   Caption         =   "Create Miscellaneous List"
   ClientHeight    =   4755
   ClientLeft      =   75
   ClientTop       =   405
   ClientWidth     =   9630
   LinkTopic       =   "Form1"
   ScaleHeight     =   4755
   ScaleWidth      =   9630
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdMain 
      Caption         =   "Print Report"
      Height          =   375
      Index           =   2
      Left            =   6360
      TabIndex        =   31
      Top             =   4200
      Width           =   1095
   End
   Begin VB.Frame Frame4 
      Caption         =   "Office"
      Height          =   1215
      Left            =   7800
      TabIndex        =   28
      Top             =   120
      Width           =   1335
      Begin VB.OptionButton optOffice 
         Caption         =   "Operating"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   30
         Top             =   720
         Width           =   1095
      End
      Begin VB.OptionButton optOffice 
         Caption         =   "Booking "
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   29
         Top             =   360
         Width           =   1095
      End
   End
   Begin VB.CheckBox chkRequest 
      Caption         =   "Include Confirmed over Allotment items"
      Height          =   195
      Left            =   3840
      TabIndex        =   27
      Top             =   3720
      Width           =   3735
   End
   Begin VB.TextBox txtItem 
      Height          =   285
      Index           =   1
      Left            =   3840
      TabIndex        =   26
      Top             =   3000
      Width           =   3735
   End
   Begin VB.CommandButton cmdContract 
      Caption         =   "..."
      Height          =   255
      Left            =   7680
      TabIndex        =   25
      Top             =   3000
      Width           =   615
   End
   Begin VB.Frame Frame3 
      Caption         =   "Select By:"
      Height          =   1215
      Left            =   240
      TabIndex        =   22
      Top             =   2760
      Width           =   1935
      Begin VB.OptionButton optSelect 
         Caption         =   "Contract"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   24
         Top             =   720
         Width           =   1455
      End
      Begin VB.OptionButton optSelect 
         Caption         =   "Inventory Pool"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   23
         Top             =   360
         Width           =   1575
      End
   End
   Begin MSComCtl2.DTPicker dtPick 
      Height          =   375
      Index           =   1
      Left            =   3840
      TabIndex        =   19
      Top             =   2160
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   661
      _Version        =   393216
      CustomFormat    =   "dd MMM yyyy"
      Format          =   40304643
      CurrentDate     =   37687
   End
   Begin VB.CheckBox chk 
      Caption         =   "Generate Supplier Message"
      Height          =   255
      Left            =   3840
      TabIndex        =   11
      Top             =   4320
      Value           =   1  'Checked
      Width           =   2295
   End
   Begin VB.TextBox txtItem 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   0
      Left            =   7680
      TabIndex        =   10
      Top             =   3360
      Width           =   1215
   End
   Begin VB.Frame Frame2 
      Caption         =   "Create By:"
      Height          =   1215
      Left            =   240
      TabIndex        =   3
      Top             =   1440
      Width           =   1935
      Begin VB.OptionButton optDate 
         Caption         =   "Allot/Cont Date"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   5
         Top             =   720
         Width           =   1575
      End
      Begin VB.OptionButton optDate 
         Caption         =   "Release Date"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   4
         Top             =   360
         Width           =   1335
      End
   End
   Begin VB.ComboBox cmbDept 
      Height          =   315
      Left            =   3840
      TabIndex        =   7
      Text            =   "cmbDept"
      Top             =   960
      Width           =   3735
   End
   Begin VB.ComboBox cmbOffice 
      Height          =   315
      Left            =   3840
      TabIndex        =   6
      Text            =   "cmbOffice"
      Top             =   570
      Width           =   3735
   End
   Begin VB.Frame Frame1 
      Caption         =   "Miscellaneous"
      Height          =   1215
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   1935
      Begin VB.OptionButton optCutoff 
         Caption         =   "Final"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   2
         Top             =   720
         Width           =   1215
      End
      Begin VB.OptionButton optCutoff 
         Caption         =   "Preliminary"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   1
         Top             =   360
         Width           =   1215
      End
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Run"
      Height          =   375
      Index           =   0
      Left            =   7560
      TabIndex        =   12
      Top             =   4200
      Width           =   975
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Cancel"
      Height          =   375
      Index           =   1
      Left            =   8640
      TabIndex        =   13
      Top             =   4200
      Width           =   975
   End
   Begin VB.ComboBox cmbAllot 
      Height          =   315
      Left            =   3840
      TabIndex        =   9
      Text            =   "cmbAllot"
      Top             =   3360
      Width           =   3735
   End
   Begin VB.ComboBox cmbInvPool 
      Height          =   315
      Left            =   3840
      TabIndex        =   8
      Text            =   "cmbInvPool"
      Top             =   2985
      Width           =   3735
   End
   Begin MSComCtl2.DTPicker dtPick 
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "d/MM/yyyy"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   3081
         SubFormatType   =   3
      EndProperty
      Height          =   375
      Index           =   0
      Left            =   3840
      TabIndex        =   21
      Top             =   1680
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   661
      _Version        =   393216
      CustomFormat    =   "dd MMM yyyy"
      Format          =   40304643
      CurrentDate     =   37687
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Begin date:"
      Height          =   255
      Index           =   2
      Left            =   2640
      TabIndex        =   20
      Top             =   1740
      Width           =   1095
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000005&
      X1              =   0
      X2              =   9600
      Y1              =   4080
      Y2              =   4080
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000010&
      X1              =   0
      X2              =   9600
      Y1              =   4065
      Y2              =   4065
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Department:"
      Height          =   255
      Index           =   1
      Left            =   2640
      TabIndex        =   18
      Top             =   990
      Width           =   1095
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Office:"
      Height          =   255
      Index           =   0
      Left            =   2640
      TabIndex        =   17
      Top             =   600
      Width           =   1095
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Allotment/Sup ID:"
      Height          =   255
      Index           =   5
      Left            =   2280
      TabIndex        =   16
      Top             =   3390
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Inventory Pool:"
      Height          =   315
      Index           =   4
      Left            =   2520
      TabIndex        =   15
      Top             =   3000
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "End Date:"
      Height          =   255
      Index           =   3
      Left            =   2520
      TabIndex        =   14
      Top             =   2220
      Width           =   1215
   End
End
Attribute VB_Name = "frmGenMisc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmbAllot_Click()
Dim txtSQL$
    txtSQL$ = "Select supplier_id FROM  inventory where inventory.allotment_id = '" & cmbAllot.List(cmbAllot.ListIndex) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        txtItem(0) = RECSET(0)("supplier_id")
    End If
End Sub
Private Sub cmbInvPool_Click()
Dim txtSQL$
    cmbAllot.clear
    txtSQL$ = "SELECT DISTINCT 0, allotment_id FROM inventory WHERE inventory_id = " & cmbInvPool.ItemData(cmbInvPool.ListIndex) & " and allotment_id <> '0' ORDER BY allotment_id"
    Call LoadBox_wText(cmbAllot, txtSQL$, 0, vALL)
End Sub
Private Sub cmbOffice_Click()
Dim txtSQL$
    txtSQL$ = "SELECT department_id, department FROM department WHERE office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " and department_id > 0 ORDER BY Department"
    Call LoadBox(cmbDept, txtSQL, 0)
End Sub
Private Sub cmdContract_Click()
Dim txtSQL$
    LoadVBForm frmAddLay2
    gCHANGEITEM = False
    Call ChooseItem(frmAddLay2.cmbType, 5)
    frmAddLay2.Show vbModal
    cmdContract.Tag = frmAddLay2.grdCnt.RowData(frmAddLay2.grdCnt.row)
    txtItem(1).Text = frmAddLay2.grdCnt.TextMatrix(frmAddLay2.grdCnt.row, 2)
    Unload frmAddLay2
End Sub
Private Sub cmdMain_Click(Index As Integer)
Dim frmTxt$, frmGrpTxt$
Dim param() As String
Dim sort() As String
Dim subrpt() As String
Dim rptName As String
Dim rptTitle As String
Dim pInvPool As String
Dim pAllot As String
Dim pOffice As String
Dim pDept As String
Dim pType As String
Dim i As Integer
Dim j As Integer

    Select Case Index:
    Case 0: 'Run Miscellaneous Lists Report
        Call create_miscList

    Case 1: 'Cancel
        Unload Me
            
    Case 2: 'Run Miscellaneous List Report
        Call create_report
    
    End Select
    
End Sub
Private Sub dtPick_LostFocus(Index As Integer)
    If Index = 0 Then
        DTPick(1).Value = Format(DTPick(0).Value, gDateFmt)
    End If
End Sub

Private Sub Form_Load()
Dim txtSQL$

    txtSQL$ = "SELECT DISTINCT inventory_id, description FROM inventory WHERE allotment_id = '0'  ORDER BY description"
    Call LoadBox_wText(cmbInvPool, txtSQL$, 0, vALL)
    'Loading = False
    
    'load offices box
    txtSQL$ = "SELECT office_id, office_name FROM office ORDER BY office_name"
    Call LoadBox_wText(cmbOffice, txtSQL$, 0, "[None]")
    txtSQL$ = "SELECT office_id FROM users where usr_id = '" & FixQuote(gUSRID) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        Call ChooseItem(cmbOffice, RECSET(0)("office_id"))
    Else
        Call ChooseItem(cmbOffice, 0)
    End If
    
    'load departments box
    cmbDept.clear
    txtSQL$ = "SELECT department_id, department FROM department where office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & "ORDER BY department"
    Call LoadBox_wText(cmbDept, txtSQL$, 0, "[None]")
    txtSQL$ = "SELECT  department_id FROM users where usr_id = '" & FixQuote(gUSRID) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then   'Office must have been retrieved from file
        Call ChooseItem(cmbDept, RECSET(0)("department_id"))
        'cmbDept.ListIndex = (RECSET(0)("department_id"))
    Else
        Call ChooseItem(cmbDept, 0)
'        cmbDept.ListIndex = 0
    End If
    
    optCutoff(1).Value = True
    optDate(0).Value = True
    optSelect(0).Value = True
    optOffice(1).Value = True
    
    DTPick(0).Value = Now()
    DTPick(1).Value = Now()

End Sub

Private Sub create_miscList()
Dim txtSQL$
Dim stDate As String, EDate As String, pInvPool As String
Dim pAllot As String, pDate As String, pTour As String
Dim pGroup As String, pSupplier As String, pType As String
Dim pOffice As String, pDept As String
Dim pContract As String
Dim j As Integer
Dim frmTxt$, frmGrpTxt$, subRptTxt$
Dim rptName As String, rptTitle As String
Dim param() As String, sort() As String, subrpt() As String
Dim email As String, subject As String, attach As String
Dim message As String
Dim supplier_list As String
Dim txtAddress$, txtName$
Dim batch_date As Date
Dim contract_date As Date
Dim found As Boolean
Dim reply&
Dim smp As VB6MousePointer
Dim Brand As String

    smp = GetMousePointer

    found = False
    supplier_list = ""
    pInvPool = ""
    pAllot = ""
    pContract = ""
    pOffice = ""
    pDept = ""
    
    pOffice = cmbOffice.ItemData(cmbOffice.ListIndex)
    pDept = cmbDept.ItemData(cmbDept.ListIndex)
    
    If optCutoff(0).Value = True Then
        pType = 0
    Else
        pType = 1
    End If
    
    If optSelect(0).Value = True Then
        If cmbInvPool.ListIndex = 0 Then
            For j = 1 To cmbInvPool.ListCount - 1
                pInvPool = pInvPool & "," & cmbInvPool.ItemData(j)
            Next j  'go to next Supplier Type
        Else
            pInvPool = pInvPool & "," & cmbInvPool.ItemData(cmbInvPool.ListIndex)
        End If
        pInvPool = mId(pInvPool, 2, Len(pInvPool))
        
        If cmbAllot.ListIndex <> 0 Then
            pAllot = pAllot & ",'" & cmbAllot.List(cmbAllot.ListIndex) & "'"
        End If
        pAllot = mId(pAllot, 2, Len(pAllot))
    Else
        If Len(cmdContract.Tag) > 0 Then
            pContract = cmdContract.Tag
        Else
            Call MsgBox("You have not selected a contract.", vbOK, GetAppTitle)
            Exit Sub
        End If
    End If
    
    'convert date formats to crystal rpts date format
    'Loop through inventory
    If optSelect(0).Value = True Or (optSelect(1).Value = True And optDate(0).Value = True) Then
    'if select by allotment or select by contract and release date
        If Len(pContract) > 0 Then
            txtSQL$ = "SELECT distinct allotment_id, allotment_date, supplier_id, cutoff_type, contract_id, convert(datetime, convert(varchar(12), detail_date)) as detail_Date, office_id, department_id FROM transfer_list_view WHERE "
        Else
            txtSQL$ = "SELECT distinct allotment_id, allotment_date, supplier_id, cutoff_type,  convert(datetime, convert(varchar(12), detail_date)) as detail_date, office_id, department_id  FROM transfer_list_view WHERE "
        End If
        If optDate(0).Value = True Then
            txtSQL$ = txtSQL$ & " allotment_date >= DATEADD(day, cutoff_days, '" & Format(DTPick(0).Value, gDateFmt) & "') AND allotment_date <= DATEADD(day, cutoff_days, '" & Format(DTPick(1).Value, gDateFmt) & "')"
        Else
            txtSQL$ = txtSQL$ & " allotment_date >= '" & Format(DTPick(0).Value, gDateFmt) & "' AND allotment_date < DATEADD(day, 1, '" & Format(DTPick(1).Value, gDateFmt) & "')"
        End If
        If Len(pInvPool) > 0 Then
            txtSQL$ = txtSQL$ & " AND inventory_id IN (" & pInvPool & ")"
        End If
        If Len(pAllot) > 0 Then
            txtSQL$ = txtSQL$ & " AND allotment_id IN (" & pAllot & ")"
        End If
        If Len(pContract) > 0 Then
            txtSQL$ = txtSQL$ & " AND contract_id IN (" & pContract & ")"
        End If
        txtSQL$ = txtSQL$ & " AND cutoff_type = " & pType
    Else
        txtSQL$ = "SELECT distinct convert(datetime, convert(varchar(12), detail_date)) as detail_Date, contract_id, supplier_id FROM misc_list_contract_view WHERE "
        txtSQL$ = txtSQL$ & " convert(datetime, convert(varchar(12), detail_Date)) >= '" & Format(DTPick(0).Value, gDateFmt) & "' AND convert(datetime, convert(varchar(12), detail_Date)) <= '" & Format(DTPick(1).Value, gDateFmt) & "'"
    End If
    If Len(pContract) > 0 Then
        txtSQL$ = txtSQL$ & " AND contract_id IN (" & pContract & ")"
    End If
    
    'If Confirmed Over Allotment items are not included,
    'impose pool_quantity condition
    If chkRequest.Value = Unchecked Then
        txtSQL$ = txtSQL$ & " AND pool_quantity IN (0,1,4)"
    End If
    
    'txtSQL$ = txtSQL$ & " AND allotment_sold > 0 "
    If optOffice(1).Value = True Then
        txtSQL$ = txtSQL$ & " AND office_id = " & pOffice & " AND department_id = " & pDept
    'Else 'force office to be Hampton and Tour Services
    '     txtSQl$ = txtSQl$ & " AND office_id = 1 AND department_id = 16"
    End If

    SetMousePointer vb6Hourglass

    If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
    'Loop through tours
        Do While Not RECSET(1).EOF
            If optSelect(0).Value = True Then 'if select by allotment
                txtSQL$ = "SELECT distinct tour_id, group_id, allotment_id, allotment_date,  contract_id, contract_name, room_type_id FROM rooming_list_view_TESTKC WHERE allotment_id = '" & RECSET(1)("allotment_id") & "' AND allotment_date = '" & RECSET(1)("allotment_date") & "' AND supplier_id = " & RECSET(1)("supplier_id")
            Else
                txtSQL$ = "SELECT distinct tour_id, group_id, detail_date, contract_id, contract_name, room_type_id FROM misc_list_contract_view WHERE contract_id = '" & RECSET(1)("contract_id") & "' AND convert(datetime, convert(varchar(12), detail_Date)) = '" & RECSET(1)("detail_date") & "'"
            End If
            If optOffice(0).Value = True Then
            'if by booking office, check there are bookings
                txtSQL$ = txtSQL$ & " AND bkg_office = '" & cmbOffice.ItemData(cmbOffice.ListIndex) & "'"
                txtSQL$ = txtSQL$ & " AND bkg_dept = '" & cmbDept.ItemData(cmbDept.ListIndex) & "'"
            End If
            If Len(pContract) > 0 Then
                txtSQL$ = txtSQL$ & " AND contract_id IN (" & pContract & ")"
            End If
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                Do While Not RECSET(0).EOF
                    'If RECSET(0)("cutoff_type") = pType Then
                        found = True
                        'Setup selection criteria for Crystal Report
                        If optSelect(0).Value = True Then
                            pDate = "Date(" & Year(RECSET(0)("allotment_date")) & ", " & Month(RECSET(0)("allotment_date")) & ", " & day(RECSET(0)("allotment_date")) & ")"
                        Else
                            pDate = "Date(" & Year(RECSET(0)("detail_date")) & ", " & Month(RECSET(0)("detail_date")) & ", " & day(RECSET(0)("detail_date")) & ")"
                        End If
                        If optSelect(0).Value = True Then 'if select by allotment
                            frmTxt$ = "{rooming_list_view.allotment_date} = " & pDate & ""
                            frmTxt$ = frmTxt$ & " AND {rooming_list_view.cutoff_type} = " & pType & ""
                            frmTxt$ = frmTxt$ & " AND {rooming_list_view.allotment_id } = '" & RECSET(0)("allotment_id") & "'"
                            frmTxt$ = frmTxt$ & " AND {rooming_list_view.contract_id} > 0"
                        Else
                            frmTxt$ = " AND {rooming_list_view.contract_id} > 0"
                            frmTxt$ = "date({rooming_list_view.detail_Date}) = " & pDate & ""
                        End If
                        'If Len(pContract) > 0 Then
                            frmTxt$ = frmTxt$ & " AND {rooming_list_view.contract_id} = " & RECSET(0)("contract_id")
                        'End If
                        frmTxt$ = frmTxt$ & " AND {rooming_list_view.tour_id} = " & RECSET(0)("tour_id")
                        frmTxt$ = frmTxt$ & " AND {rooming_list_view.group_id} = " & RECSET(0)("group_id")
                        frmTxt$ = frmTxt$ & " AND {rooming_list_view.room_type_id}= " & RECSET(0)("room_type_id")
                        frmTxt$ = frmTxt$ & " AND {rooming_list_view.supplier_type}= 5"
                        If Len(pInvPool) > 0 Then
                            frmTxt$ = frmTxt$ & " AND {rooming_list_view.inventory_id} IN [" & pInvPool & "]"
                        End If
                        If optOffice(1).Value = True Then
                            frmTxt$ = frmTxt$ & " AND {rooming_list_view.office_id} = " & pOffice
                            frmTxt$ = frmTxt$ & " AND {rooming_list_view.department_id} = " & pDept
                        Else
                            frmTxt$ = frmTxt$ & " AND {rooming_list_view.bkg_office} = " & pOffice
                            frmTxt$ = frmTxt$ & " AND {rooming_list_view.bkg_dept} = " & pDept
                        End If

                        If chkRequest.Value = Unchecked Then
                            frmTxt$ = frmTxt$ & " AND {rooming_list_view.pool_quantity} IN [0,1,4]"
                        End If
                        frmGrpTxt$ = ""
                        
                        'Setup parameters for Crystal Report
                        ReDim subrpt(0)
                        ReDim param(8)
                        If optSelect(0).Value = True Then 'if select by allotment
                            param(1) = CStr(RECSET(0)("allotment_id"))
                        Else
                            param(1) = CStr(RECSET(0)("contract_id"))
                        End If
                        param(2) = CStr(Format(pDate, gDateFmt))
                        param(3) = CDbl(RECSET(0)("tour_id"))
                        param(4) = CDbl(RECSET(0)("group_id"))
                        param(5) = CDbl(pType)
                        param(6) = CStr(1)
                        If chkRequest.Value = Unchecked Then
                            param(7) = CStr("0,1,4")
                        Else
                            param(7) = CStr("0,1,2,4")
                        End If
                        param(8) = CStr(gOffID)
                        
                        ReDim sort(0)
                        
                        'Create and save Crystal Report
                        If optSelect(0).Value = True Then 'if select by allotment
                            If optOffice(1).Value = True Then   'if operating office
                                rptName = gRPTDIR & "misc_list_tour2.rpt"
                            Else
                                rptName = gRPTDIR & "misc_list_tour2_bkg.rpt"
                            End If
                        Else
                            If optOffice(1).Value = True Then   'if operating office
                                rptName = gRPTDIR & "misc_list_contract_tour2.rpt"
                            Else
                                rptName = gRPTDIR & "misc_list_contract_tour2_bkg.rpt"
                            End If
                        End If
                        
                        rptTitle = "Miscellaneous List"
                        email = ""
                        subject = ""
                        
                        If optSelect(0).Value = True Then 'if select by allotment
                            attach = "RList_" & RECSET(0)("tour_id") & "_" & RECSET(0)("group_id") & "_" & Format(RECSET(1)("allotment_date"), gDateFmt) & "_" & RECSET(1)("allotment_id") & "_" & Format(Now(), "dMMMyyyyhhmmss") & ".rtf"
                        Else
                            attach = "RList_" & RECSET(0)("tour_id") & "_" & RECSET(0)("group_id") & "_" & Format(RECSET(1)("detail_date"), gDateFmt) & "_" & RECSET(1)("contract_id") & "_" & Format(Now(), "dMMMyyyyhhmmss") & ".rtf"
                        End If
                        If chk.Value = vbChecked Then
                            Call SaveReport(rptTitle, rptName, frmTxt$, param(), sort(), frmGrpTxt$, subrpt(), email, subject, attach)
                            'KC 12/12/2002 - update inventory_detail with new release_action.
                            
                            'Create message to supplier
                            'email or fax address - use same code as request messages
                            'KC Mod 1812
                            'Add res message contact as preferred contact
                            txtSQL$ = "SELECT rtrim(replace(name, '(AWP)', '')) as name, reservation_email, reservation_fax, country_id FROM supplier WHERE supplier_id = " & RECSET(1)("supplier_id")
                            If ATTEMPT(3, QUERY, txtSQL$, False) > 0 Then
                                If Len(Format(RECSET(3)("reservation_email"))) > 1 Then
                                    txtAddress$ = "SMTP:" & Format(RECSET(3)("reservation_email"))
                                Else
                                    If Not vb6IsNull(RECSET(3)("reservation_fax")) Then
                                        txtAddress$ = "fax:@" & RECSET(3)("reservation_fax")
                                    End If
                                End If
                                txtName$ = Format(RECSET(3)("name"))
                                
                                If optSelect(0).Value = True Then 'if select by allotment
                                    contract_date = RECSET(1)("allotment_date")
                                Else
                                    contract_date = Format(RECSET(1)("detail_date"), gDateFmt)
                                End If
                                
                                 'get user name
                                 'get user company
                                'include fax server address
                                txtSQL$ = "SELECT first_name + ' ' + last_name as user_name, company_name, a.office_name, a.office_id, a.department_id, department, a.fax, phone, a.address_1, a.address_2, a.address_3, rtrim(a.city) as city, a.zip, a.state_name, a.country_name, fax_address FROM users, company, department_view as a WHERE usr_id = '" & FixQuote(gUSRID) & "' AND users.company_code = company.company_code AND users.department_id = a.department_id"
                                If ATTEMPT(2, QUERY, txtSQL$, True) > 0 Then
                                                                
                                    'Insert the All Ways Travel brand name
                                    Brand = ""
                                    If pOffice = 20 Then
                                        txtSQL$ = "SELECT upper(description) as description FROM dbo.lookup (nolock) WHERE type = 'BRAND TYPE' AND id = 18"
                                        If ATTEMPT(4, QUERY, txtSQL$, False) > 0 Then
                                            Brand = Trim(RECSET(4)("description")) & " "
                                        End If
                                    End If
                                
                                    subject = Brand & "Final List for " & RECSET(3)("name") & " for " & Format(contract_date, gDateFmt)
                                    message = ""
                                     If Left(txtAddress$, 3) = "fax" Then
                                        If Len(RECSET(2)("fax_address")) > 0 Then
                                            txtAddress$ = "SMTP:" & RECSET(2)("fax_address")
                                            'subject = "Final List for " & RECSET(3)("name") & " for " & contract_date
                                            message = "::p=high"
                                            message = message & vbCr & vbLf & "::Reservation Manager," & Trim(Left(RECSET(3)("name"), 28))
                                            message = message & "," & RECSET(3)("reservation_fax")
                                        Else
                                            message = "<~company=" & RECSET(3)("name") & "><~attention=Reservation Manager><~ref=Final List for " & RECSET(0)("contract_name") & " for " & Format(contract_date, gDateFmt) & " ><~sender=" & RECSET(2)("user_name") & ">"
                                            message = message & "<~priority=20>"
                                        End If
                                    End If
                                    message = message & vbCr & vbLf & vbCr & vbLf & vbCr & vbLf & "Please find attached Final List for " & RECSET(0)("contract_name") & " for " & Format(contract_date, gDateFmt)
                                    
                                    If Not (pOffice = 8 And (pDept = 57 Or pDept = 59)) And pOffice <> 18 And pOffice <> 19 Then
                                        message = message & vbCr & vbLf & vbCr & vbLf
                                        
                                        If pOffice = 14 Then
                                            'Topdeck Office
                                            message = message & "VENDOR: For payment, please retain this advice and forward with your Tax Invoice to: Topdeck Tours Pty Ltd, PO Box 10306, Adelaide Street, BRISBANE QLD 4000 AUSTRALIA or email to accounts@topdeck.travel or fax to +61 7 3041 8199."
                                        Else
                                            message = message & "VENDOR: For payment, please retain this advice and forward with your Tax Invoice to: Australian Pacific Touring Pty Ltd, PO Box 850, MOORABBIN VIC 3189 AUSTRALIA or email to accpay@aptouring.com.au or fax to +61 3 8526 1780."
                                        End If
                                        
                                        message = message & "  Please note: any amendments to this advice (additional bookings or cancellations) should also be provided with your invoice."
                                    End If
                                    
                                    message = message & vbCr & vbLf & vbCr & vbLf & "Thanks & Regards,"
                                    message = message & vbCr & vbLf & vbCr & vbLf & RECSET(2)("user_name")
                                    'Connections Office
                                    If RECSET(2)("office_id") = 14 Then
                                        message = message & vbCr & vbLf & RECSET(2)("office_name") & vbCr & vbLf & RECSET(2)("department")
                                    ElseIf RECSET(2)("office_id") = 8 And (RECSET(2)("department_id") = 57 Or RECSET(2)("department_id") = 59) Then  'Top Deck Travel
                                        message = message & vbCr & vbLf & "Top Deck Travel" & vbCr & vbLf & RECSET(2)("department")
                                    ElseIf RECSET(2)("office_id") = 3 And (RECSET(2)("department_id") = 58) Then   'Billy Can/Sahara
                                        'KC Mod 2163, 5 Oct 2006
                                        'message = message & vbCr & vbLf & "Billy Can/Sahara Adventures" & vbCr & vbLf & RECSET(2)("department")
                                        message = message & vbCr & vbLf & "Intrepid Connections" & vbCr & vbLf & RECSET(2)("department")
                                    ElseIf RECSET(2)("office_id") = 18 Then
                                        message = message & vbCr & vbLf & "The Captain's Choice Tour" & vbCr & vbLf & RECSET(2)("department")
                                    ElseIf RECSET(2)("office_id") = 19 Then
                                        message = message & vbCr & vbLf & "GW Travel Limited" & vbCr & vbLf & RECSET(2)("department")
                                    Else
                                        message = message & vbCr & vbLf & RECSET(2)("company_name") & vbCr & vbLf & RECSET(2)("department")
                                    End If
                                    message = message & vbCr & vbLf & "Phone: " & RECSET(2)("phone")
                                    message = message & vbCr & vbLf & "Fax: " & RECSET(2)("fax")
                                    message = message & vbCr & vbLf & vbCr & vbLf & RECSET(2)("address_1")
                                    If Len(RECSET(2)("address_2")) > 0 Then
                                        message = message & vbCr & vbLf & RECSET(2)("address_2")
                                    End If
                                    If Len(RECSET(2)("address_3")) > 0 Then
                                        message = message & vbCr & vbLf & RECSET(2)("address_3")
                                    End If
                                    message = message & vbCr & vbLf & RECSET(2)("city") & "   " & RECSET(2)("state_name") & "   " & RECSET(2)("zip")
                                    'message = message & vbCr & vbLf & RECSET(2)("state_name")
                                    message = message & vbCr & vbLf & RECSET(2)("country_name")
                                End If
                                
                                'message = FixQuote(message)
                                
                                txtSQL$ = "INSERT INTO message (trip_id, message_id, supplier_id, creation_date, usr_id, message_subject, message_content, message_code, message_status, recipient_name, recipient_address, message_source, attachment_name) Values (" & RECSET(1)("supplier_id") & ", " & CDbl(GetId("MESSAGE")) & ", " & RECSET(1)("supplier_id") & ", convert(datetime,GETDATE(),1), '" & FixQuote(gUSRID) & "', '" & FixQuote(subject) & "', '" & FixQuote(message) & "', 1, 'Pending', '" & FixQuote(txtName$) & "', '" & FixQuote(txtAddress$) & "', 'S', '" & attach & "')"
                                If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                                    Exit Sub
                                End If
                            End If
                        Else
                            Call ViewReport(rptTitle, rptName, frmTxt$, param(), sort(), frmGrpTxt$, subrpt())
                        End If
            
                    RECSET(0).MoveNext
                Loop
                frmTxt$ = ""
                'setup parameters - should be release date
                ReDim param(6)
            Else
                'If found = False Then
                '    Call MsgBox("No items were found", vbOKOnly, GetAppTitle)
                'End If
            End If
            RECSET(1).MoveNext
        Loop    'next inventory item
    Else    'no inventory found
        SetMousePointer smp
        Call MsgBox("No items were found", vbOKOnly, GetAppTitle)
    End If
    SetMousePointer smp
End Sub

Private Sub optSelect_Click(Index As Integer)
Dim txtSQL$
    Select Case Index
    Case 0: 'Allotment Code
        cmdContract.Visible = False
        txtItem(1).Visible = False
        txtItem(1).Text = ""
        lbl(5).Visible = True
        cmbInvPool.Visible = True
        cmbAllot.Visible = True
        txtItem(0).Visible = True
        
        lbl(4).Caption = "Inventory Pool:"
        lbl(5).Caption = "Allotment/Sup ID:"
        txtSQL$ = "SELECT DISTINCT inventory_id, description FROM inventory WHERE allotment_id = '0'  ORDER BY description"
        Call LoadBox_wText(cmbInvPool, txtSQL$, 0, vALL)

    Case 1:
        lbl(5).Visible = False
        cmbInvPool.Visible = False
        cmbAllot.Visible = False
        txtItem(0).Visible = False
        txtItem(0).Text = ""
        cmdContract.Visible = True
        txtItem(1).Visible = True
        
        lbl(4).Caption = "Contract:"
        lbl(5).Caption = ""
        
    End Select
    
End Sub

Private Sub create_report()
Dim txtSQL$
Dim frmTxt$, frmGrpTxt$ ', subfrmtxt$
Dim rptName As String, rptTitle As String
Dim param() As String, sort() As String, subfrmTxt() As String
Dim stDate As String
Dim EDate As String
Dim pOffice As String, pDept As String, pCity As String, pType As Integer
    
    frmTxt$ = ""
    frmGrpTxt = ""
    pOffice = cmbOffice.ItemData(cmbOffice.ListIndex)
    pDept = cmbDept.ItemData(cmbDept.ListIndex)
    If optCutoff(0).Value = True Then
        pType = 0
    Else
        pType = 1
    End If

    ReDim sort(0)
    ReDim subfrmTxt(0)
    ReDim param(0)
    
    'convert date formats to crystal rpts date format
    stDate = "Date(" & Year(DTPick(0).Value) & ", " & Month(DTPick(0).Value) & ", " & day(DTPick(0).Value) & ")"
    EDate = "Date(" & Year(DTPick(1).Value) & ", " & Month(DTPick(1).Value) & ", " & day(DTPick(1).Value) & ")"
        
    'KC Mod 2509, 27 Sep, 2007
    'Replace curr_inv_misc.rpt with parameter driven curr_inv_misc_SP.
    
'    If optDate(0).Value = True Then 'if release date
'        frmTxt$ = frmTxt$ & "{inventory_view.allotment_date} >= " & stDate & " + {inventory_view.cutoff_days} AND"
'        frmTxt$ = frmTxt$ & " {inventory_view.allotment_date} <= " & EDate & "  + {inventory_view.cutoff_days}"
'    Else 'if transfer date
'        frmTxt$ = frmTxt$ & "{inventory_view.allotment_date} >= " & stDate & " AND {inventory_view.allotment_date} <= " & EDate
'    End If
'    frmTxt$ = frmTxt & " AND {inventory_view.cutoff_type} = " & pType
'    frmTxt$ = frmTxt & " AND {inventory_view.office_id} in [" & pOffice & "]"
'    frmTxt$ = frmTxt & " AND {inventory_view.department_id} in [" & pDept & "]"

    ReDim param(9)
    param(1) = Format(DTPick(0).Value, gDateFmt)
    param(2) = Format(DTPick(1).Value, gDateFmt)
    param(3) = CDbl(pType)
    If optDate(0).Value = True Then 'if release date
        param(4) = CDbl(0)
    Else
        param(4) = CDbl(1)
    End If
    param(5) = CDbl(pOffice)
    param(6) = CDbl(pDept)
    param(7) = 0
    param(8) = ""
    param(9) = 0
    If optSelect(0).Value = True Then
        If cmbInvPool.ListIndex = 0 Then
            param(7) = 0
        Else
            param(7) = cmbInvPool.ItemData(cmbInvPool.ListIndex)
        End If
        If cmbAllot.ListIndex = 0 Then
            param(8) = ""
        Else
            param(8) = cmbAllot.List(cmbAllot.ListIndex)
        End If
    Else
        param(7) = 0
        param(8) = ""
        If Len(cmdContract.Tag) > 0 Then
            param(9) = cmdContract.Tag
        Else
            param(9) = 0
        End If
    End If
    rptTitle = "Miscellaneous Release Report"
    rptName = gRPTDIR & "curr_inv_misc_SP.rpt"

    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())

End Sub
