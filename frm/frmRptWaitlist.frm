VERSION 5.00
Begin VB.Form frmRptWaitlist 
   Caption         =   "Tour Services Reports"
   ClientHeight    =   7260
   ClientLeft      =   75
   ClientTop       =   405
   ClientWidth     =   7425
   LinkTopic       =   "Form2"
   ScaleHeight     =   7260
   ScaleWidth      =   7425
   StartUpPosition =   3  'Windows Default
   Begin VB.CheckBox chkInvType 
      Caption         =   "EXCLUDE AF and AR inventory"
      Height          =   375
      Index           =   1
      Left            =   120
      TabIndex        =   26
      Top             =   5640
      Width           =   1935
   End
   Begin VB.CheckBox chkInvType 
      Caption         =   "AF and AR inventory only"
      Height          =   375
      Index           =   0
      Left            =   120
      TabIndex        =   25
      Top             =   5160
      Width           =   1935
   End
   Begin Odyssey.ctlGetOfficeDept ctlGetOfficeDept1 
      Height          =   2775
      Left            =   120
      TabIndex        =   24
      Top             =   120
      Width           =   4815
      _ExtentX        =   8493
      _ExtentY        =   4895
   End
   Begin VB.CheckBox chkSingle 
      Caption         =   "Single Status?"
      Height          =   255
      Left            =   5040
      TabIndex        =   23
      Top             =   2880
      Width           =   1695
   End
   Begin VB.ListBox lstSupType 
      Height          =   2985
      Left            =   5640
      Style           =   1  'Checkbox
      TabIndex        =   15
      Top             =   3600
      Width           =   1575
   End
   Begin VB.ListBox lstComm 
      Height          =   1185
      Left            =   3360
      Style           =   1  'Checkbox
      TabIndex        =   13
      Top             =   3720
      Width           =   2055
   End
   Begin VB.Frame Frame1 
      Caption         =   "Select Inventory Type"
      Height          =   2415
      Left            =   5040
      TabIndex        =   6
      Top             =   360
      Width           =   2175
      Begin VB.OptionButton optInv 
         Caption         =   "Tour"
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   27
         Top             =   1440
         Width           =   795
      End
      Begin VB.OptionButton optInv 
         Caption         =   "All"
         Height          =   255
         Index           =   4
         Left            =   120
         TabIndex        =   21
         Top             =   1800
         Width           =   855
      End
      Begin VB.OptionButton optInv 
         Caption         =   "Specific Inventory Pool"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   9
         Top             =   1080
         Width           =   2000
      End
      Begin VB.OptionButton optInv 
         Caption         =   "All Other Inventory"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   8
         Top             =   720
         Width           =   1815
      End
      Begin VB.OptionButton optInv 
         Caption         =   "FIT"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   7
         Top             =   360
         Width           =   1095
      End
   End
   Begin VB.ListBox lstStatus 
      Height          =   1410
      Left            =   3360
      Style           =   1  'Checkbox
      TabIndex        =   3
      Top             =   5175
      Width           =   2055
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Cancel"
      Height          =   375
      Index           =   2
      Left            =   6480
      TabIndex        =   2
      Top             =   6840
      Width           =   735
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Print"
      Enabled         =   0   'False
      Height          =   375
      Index           =   1
      Left            =   5580
      TabIndex        =   1
      Top             =   6840
      Width           =   735
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "View"
      Height          =   375
      Index           =   0
      Left            =   4680
      TabIndex        =   0
      Top             =   6840
      Width           =   735
   End
   Begin VB.Frame Frame2 
      Caption         =   "Tour"
      Height          =   1815
      Index           =   1
      Left            =   120
      TabIndex        =   16
      Top             =   3240
      Width           =   2895
      Begin VB.ComboBox cmbSeason 
         Height          =   315
         Left            =   840
         TabIndex        =   20
         Text            =   "cmbSeason"
         Top             =   240
         Width           =   1980
      End
      Begin VB.ListBox lstTour 
         Height          =   960
         Left            =   840
         Style           =   1  'Checkbox
         TabIndex        =   18
         Top             =   720
         Width           =   1980
      End
      Begin VB.Label Label7 
         Caption         =   "Season"
         Height          =   255
         Left            =   120
         TabIndex        =   19
         Top             =   240
         Width           =   615
      End
      Begin VB.Label Label6 
         Caption         =   "Tour"
         Height          =   255
         Left            =   120
         TabIndex        =   17
         Top             =   720
         Width           =   495
      End
   End
   Begin VB.Frame Frame2 
      Height          =   1815
      Index           =   2
      Left            =   120
      TabIndex        =   22
      Top             =   3240
      Width           =   2895
   End
   Begin VB.Frame Frame2 
      Caption         =   "Inventory Pool"
      Height          =   1815
      Index           =   0
      Left            =   120
      TabIndex        =   10
      Top             =   3240
      Width           =   2895
      Begin VB.ComboBox cmbInvPool 
         Height          =   315
         Left            =   840
         TabIndex        =   11
         Text            =   "cmbInvPool"
         Top             =   240
         Width           =   1935
      End
      Begin VB.Label Label3 
         Caption         =   "Inventory Pool"
         Height          =   375
         Left            =   120
         TabIndex        =   12
         Top             =   240
         Width           =   735
      End
   End
   Begin VB.Label lbl 
      Caption         =   "Communication Status"
      Height          =   255
      Left            =   3360
      TabIndex        =   14
      Top             =   3240
      Width           =   1575
   End
   Begin VB.Label Label2 
      Caption         =   "Supplier Type"
      Height          =   255
      Left            =   5640
      TabIndex        =   5
      Top             =   3240
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "Status"
      Height          =   255
      Left            =   3360
      TabIndex        =   4
      Top             =   4920
      Width           =   1095
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000005&
      X1              =   0
      X2              =   7200
      Y1              =   6735
      Y2              =   6735
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000003&
      X1              =   0
      X2              =   7200
      Y1              =   6720
      Y2              =   6720
   End
End
Attribute VB_Name = "frmRptWaitlist"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub chkSingle_Click()

    If chkSingle.Value = vbChecked Then
        lstComm.enabled = False
        lstStatus.enabled = False
        lstSupType.enabled = False
        If optInv(3).Value = True Then
'            cmbSeason.Enabled = False
'            lstTour.Enabled = False
            optInv(0).enabled = False
            optInv(1).enabled = False
            optInv(2).enabled = False
        End If
        optInv(4).Value = True
    Else
        lstComm.enabled = True
        lstStatus.enabled = True
        lstSupType.enabled = True
        cmbSeason.enabled = True
        lstTour.enabled = True
        optInv(0).enabled = True
        optInv(1).enabled = True
        optInv(2).enabled = True
    End If
    
End Sub
Private Sub cmbSeason_Click()
    Dim txtSQL$
    txtSQL$ = "SELECT DISTINCT tour_id, description FROM tour WHERE season = " & cmbSeason.ItemData(cmbSeason.ListIndex) & " ORDER BY description"
    'KC 29/12/2003 Mod 957, allow 'All' option
    Call LoadBox_wText(lstTour, txtSQL$, 0, "All")
End Sub
Private Sub cmdMain_Click(Index As Integer)
Dim i                   As Integer
Dim j                   As Integer
Dim pSupType As String, pStatus As String
Dim pComm As String, pSupplier As String
Dim pOffice As String, pDept As String
Dim pInvPool As String, pTour As String, pUser As String
Dim pSeason As String
Dim frmTxt$, srchtxt$
Dim noInvPool As Boolean, noSupType As Boolean
Dim noStatus As Boolean, noCStat As Boolean
Dim noTour As Boolean
Dim frmGrpTxt$
Dim rptName As String
Dim rptTitle As String
Dim sort() As String
Dim subfrmTxt() As String
Dim param() As String

    Select Case Index:
    Case 0:     'View Report
        If chkSingle.Value = vbUnchecked Then 'if not single status report
            If Me.ctlGetOfficeDept1.GetSelectedOfficeCount <> 1 Then
                Call MsgBox("You must select ONE Office to print report for.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
            If optInv(2).Value = True And cmbInvPool.ListIndex < 0 Then
                Call MsgBox("You must select a vaild Inventory Pool.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
            If lstSupType.ListIndex < 0 Then
                Call MsgBox("You must select a vaild Supplier Type.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
            If lstStatus.ListIndex < 0 Then
                Call MsgBox("You must select a vaild Status.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
            If lstComm.ListIndex < 0 Then
                Call MsgBox("You must select a vaild Communication Status.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
        End If
        
        pSupType = ""
        pStatus = ""
        pComm = ""
        pInvPool = ""
        pTour = ""
        pOffice = ""
        pDept = ""
        pUser = ""
        pSeason = 0
        
        pOffice = Replace(Me.ctlGetOfficeDept1.GetSelectedOfficesKey, vbTab, ",")
        pDept = Replace(Me.ctlGetOfficeDept1.GetSelectedDepartmentsKey, vbTab, ",")
        noInvPool = False
        noStatus = False
        noSupType = False
        noTour = False
        noCStat = False
        
        If optInv(0).Value = True Then  'if FIT
            pInvPool = cmbInvPool.ItemData(cmbInvPool.ListIndex)
            pInvPool = pInvPool & ",-1" 'include items with no inventory
            noInvPool = False
            If Len(pInvPool) < 1 Then
                Call MsgBox("Could not find FIT Inventory Pool.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
        ElseIf optInv(2).Value = True Then
                If cmbInvPool.ListIndex > 0 Then
                    pInvPool = cmbInvPool.ItemData(cmbInvPool.ListIndex)
                Else
                    Call MsgBox("You must select a specific inventory pool.", vbOKOnly, GetAppTitle)
                    Exit Sub
                End If
        ElseIf optInv(1).Value = True Then
            pInvPool = cmbInvPool.ItemData(cmbInvPool.ListIndex)
            noInvPool = True

            If Len(pInvPool) < 1 Then
                MsgBox "Please select a valid Inventory Pool", vbOKOnly, GetAppTitle
                Exit Sub
            End If
        ElseIf optInv(3) = True Then
            
            pSeason = cmbSeason.ItemData(cmbSeason.ListIndex)
            'loop for all tours
            If lstTour.Selected(0) = True Then
                noTour = True
            Else
                For j = 1 To lstTour.ListCount - 1
                    If lstTour.Selected(j) = True Then
                        pTour = pTour & "," & lstTour.ItemData(j)
                    End If
                Next j  'go to next tour
                pTour = mId(pTour, 2, Len(pTour))
            End If
            If Len(pTour) < 1 And noTour = False Then
                MsgBox "Please select a valid Tour", vbOKOnly, GetAppTitle
                Exit Sub
            End If
        ElseIf optInv(4) = True Then
            'all items
        End If
        
        If chkSingle.Value = vbUnchecked Then

            If lstSupType.Selected(0) = True Then
                noSupType = True
            End If
            For j = 1 To lstSupType.ListCount - 1
                If lstSupType.Selected(j) = True Then
                    pSupType = pSupType & "," & lstSupType.ItemData(j)
                End If
            Next j
            pSupType = mId(pSupType, 2, Len(pSupType))
            If Len(pSupType) < 1 And noSupType = False Then
                MsgBox "Please select a valid Supplier Type", vbOKOnly, GetAppTitle
                Exit Sub
            End If
        Else
            pSupType = 4 'force supplier type as coach for single status
        End If
                
        If chkSingle.Value = vbUnchecked Then
            If lstStatus.Selected(0) = True Then
                noStatus = True
            End If
            For j = 1 To lstStatus.ListCount - 1
                If lstStatus.Selected(j) = True Or lstStatus.Selected(0) = True Then
                    pStatus = pStatus & "," & lstStatus.ItemData(j)
                    If lstStatus.ItemData(j) = 0 And chkInvType(0).Value = vbChecked Then
                        pStatus = pStatus & ",4"
                    End If
                End If
            Next j
            pStatus = mId(pStatus, 2, Len(pStatus))
            If Len(pStatus) < 1 And noStatus = False Then
                MsgBox "Please select a valid Status", vbOKOnly, GetAppTitle
                Exit Sub
            End If

            If lstComm.Selected(0) = True Then
                noCStat = True
            End If
            For j = 1 To lstComm.ListCount - 1
                If lstComm.Selected(j) = True Or lstComm.Selected(0) = True Then
                    pComm = pComm & ",'" & lstComm.List(j) & "'"
                End If
            Next j
            pComm = mId(pComm, 2, Len(pComm))
            If Len(pComm) < 1 And noCStat = False Then
                MsgBox "Please select a valid Communication Status", vbOKOnly, GetAppTitle
                Exit Sub
            End If
            pUser = "'" & FixQuote(gUSRID) & "'"
            frmTxt$ = ""
        End If
        
        If lstStatus.Selected(0) = True Or lstStatus.Selected(1) = True Or lstStatus.Selected(2) = True Or lstStatus.Selected(3) = True Then
            If optInv(3).Value = False And optInv(4).Value = False Then 'looking by inv_pool
                frmTxt$ = frmTxt$ & "{on_request_rpt_view.office_id} IN [" & pOffice & "] "
                frmTxt$ = frmTxt$ & "AND {on_request_rpt_view.department_id} IN [" & pDept & "] "
                If noInvPool = True Then
                    frmTxt$ = frmTxt$ & "AND NOT({on_request_rpt_view.inventory_id} IN [" & pInvPool & "]) "
                Else
                    frmTxt$ = frmTxt$ & "AND {on_request_rpt_view.inventory_id} IN [" & pInvPool & "] "
                End If
                If noStatus = False Then
                    frmTxt$ = frmTxt$ & "AND {on_request_rpt_view.pool_quantity} IN [" & pStatus & "] "
                End If
                If noSupType = False Then
                    frmTxt$ = frmTxt$ & "AND {on_request_rpt_view.supplier_type} IN [" & pSupType & "] "
                End If
                If noCStat = False Then
                    frmTxt$ = frmTxt$ & "AND  {on_request_rpt_view.cstat} IN [" & pComm & "]"
                End If
                If chkInvType(0).Value = vbChecked Then
                    frmTxt$ = frmTxt$ & "AND  {on_request_rpt_view.inv_type} IN ['AF','AR']"
                End If
                If chkInvType(1).Value = vbChecked Then
                    frmTxt$ = frmTxt$ & "AND  NOT({on_request_rpt_view.inv_type} IN ['AF','AR'])"
                End If
                frmGrpTxt$ = ""
                ReDim param(0)
                ReDim sort(0)
                ReDim subfrmTxt(0)
                rptName = gRPTDIR & "on_request1.rpt"
                rptTitle = "On Request/Cancellation Report"
            ElseIf optInv(3).Value = True Then 'by tour
                frmTxt$ = frmTxt$ & "{on_request_rpt_view.office_id} = " & pOffice & " "
                frmTxt$ = frmTxt$ & "AND {on_request_rpt_view.department_id} = " & pDept & " "
                frmTxt$ = frmTxt$ & "AND {on_request_rpt_view.tour_id} IN [" & pTour & "] "
                If noStatus = False Then
                    frmTxt$ = frmTxt$ & "AND {on_request_rpt_view.pool_quantity} IN [" & pStatus & "] "
                End If
                If noSupType = False Then
                    frmTxt$ = frmTxt$ & "AND {on_request_rpt_view.supplier_type} IN [" & pSupType & "] "
                End If
                If noCStat = False Then
                    frmTxt$ = frmTxt$ & "AND  {on_request_rpt_view.cstat} IN [" & pComm & "]"
                End If
                frmGrpTxt$ = ""
                ReDim param(7)
                param(1) = CStr(pOffice)
                param(2) = CStr(pDept)
                param(3) = CStr(pStatus)
                param(4) = CStr(pSupType)
                param(5) = CStr(pComm)
                param(6) = CStr(pTour)
                param(7) = CStr(pUser)
                ReDim sort(0)
                ReDim subfrmTxt(0)
                rptName = gRPTDIR & "on_request_tour.rpt"
                rptTitle = "On Request/Cancellation Report"
            Else    'All
                frmTxt$ = frmTxt$ & "{on_request_rpt_view.office_id} IN [" & pOffice & "] "
                frmTxt$ = frmTxt$ & "AND {on_request_rpt_view.department_id} IN [" & pDept & "] "
                If noStatus = False Then
                    frmTxt$ = frmTxt$ & "AND {on_request_rpt_view.pool_quantity} IN [" & pStatus & "] "
                End If
                If noSupType = False Then
                    frmTxt$ = frmTxt$ & "AND {on_request_rpt_view.supplier_type} IN [" & pSupType & "] "
                End If
                If noCStat = False Then
                    frmTxt$ = frmTxt$ & "AND  {on_request_rpt_view.cstat} IN [" & pComm & "]"
                End If
                If chkInvType(0).Value = vbChecked Then
                    frmTxt$ = frmTxt$ & "AND  {on_request_rpt_view.inv_type} IN ['AF','AR']"
                End If
                If chkInvType(1).Value = vbChecked Then
                    frmTxt$ = frmTxt$ & "AND  NOT({on_request_rpt_view.inv_type} IN ['AF','AR'])"
                End If
                frmGrpTxt$ = ""
                ReDim param(0)
                ReDim sort(0)
                ReDim subfrmTxt(0)
                rptName = gRPTDIR & "on_request1.rpt"
                rptTitle = "On Request/Cancellation Report"
            End If

            Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
        End If
        frmTxt$ = ""
        If lstStatus.Selected(0) = True Or lstStatus.Selected(4) = True And chkSingle.Value = vbUnchecked Then
            If optInv(3).Value = False And optInv(4).Value = False Then  'looking by inv_pool
                frmTxt$ = frmTxt$ & "{waitlist_rpt_view.office_id} IN [" & pOffice & "] "
                frmTxt$ = frmTxt$ & "AND {waitlist_rpt_view.department_id} IN [" & pDept & "] "
                If noInvPool = True Then
                    frmTxt$ = frmTxt$ & "AND NOT({waitlist_rpt_view.inventory_id} IN [" & pInvPool & "]) "
                Else
                    frmTxt$ = frmTxt$ & "AND {waitlist_rpt_view.inventory_id} IN [" & pInvPool & "] "
                End If
                frmTxt$ = frmTxt$ & "AND {waitlist_rpt_view.pool_quantity} IN [4] "
                If noSupType = False Then
                    frmTxt$ = frmTxt$ & "AND {waitlist_rpt_view.supplier_type} IN [" & pSupType & "] "
                End If
                If noCStat = False Then
                End If
                If chkInvType(0).Value = vbChecked Then
                    frmTxt$ = frmTxt$ & "AND  {waitlist_rpt_view.inv_type} IN ['AF','AR']"
                End If
                If chkInvType(1).Value = vbChecked Then
                    frmTxt$ = frmTxt$ & "AND  NOT({waitlist_rpt_view.inv_type} IN ['AF','AR'])"
                End If
                frmGrpTxt$ = ""
                ReDim param(0)
                ReDim sort(0)
                ReDim subfrmTxt(0)
                rptName = gRPTDIR & "wait_rpt.rpt"
                rptTitle = "Waitlist Report"
            ElseIf optInv(3).Value = True Then  'by tour
                frmTxt$ = frmTxt$ & "{waitlist_rpt_tour_view.office_id} = " & pOffice & " "
                frmTxt$ = frmTxt$ & "AND {waitlist_rpt_tour_view.department_id} = " & pDept & " "
                If Len(pTour) > 0 Then
                    frmTxt$ = frmTxt$ & "AND {waitlist_rpt_tour_view.tour_id} IN [" & pTour & "] "
                End If
                frmTxt$ = frmTxt$ & "AND {waitlist_rpt_tour_view.pool_quantity} IN [4] "
                If noSupType = False Then
                    frmTxt$ = frmTxt$ & "AND {waitlist_rpt_tour_view.supplier_type} IN [" & pSupType & "] "
                End If
                If noCStat = False Then
                    frmTxt$ = frmTxt$ & "AND  {waitlist_rpt_tour_view.cstat} IN [" & pComm & "]"
                End If
                If chkInvType(0).Value = vbChecked Then
                    frmTxt$ = frmTxt$ & "AND  {waitlist_rpt_tour_view.inv_type} IN ['AF','AR']"
                End If
                If chkInvType(1).Value = vbChecked Then
                    frmTxt$ = frmTxt$ & "AND  NOT({waitlist_rpt_tour_view.inv_type} IN ['AF','AR'])"
                End If
                frmGrpTxt$ = ""
                ReDim param(0)
                ReDim sort(0)
                ReDim subfrmTxt(0)
                rptName = gRPTDIR & "wait_rpt_tour.rpt"
                rptTitle = "Waitlist"
            Else    'All
                frmTxt$ = frmTxt$ & "{waitlist_rpt_view.office_id} IN [" & pOffice & "] "
                frmTxt$ = frmTxt$ & "AND {waitlist_rpt_view.department_id} IN [" & pDept & "] "
                frmTxt$ = frmTxt$ & "AND {waitlist_rpt_view.pool_quantity} IN [4] "
                If noSupType = False Then
                    frmTxt$ = frmTxt$ & "AND {waitlist_rpt_view.supplier_type} IN [" & pSupType & "] "
                End If
                If noCStat = False Then
                    frmTxt$ = frmTxt$ & "AND  {waitlist_rpt_view.cstat} IN [" & pComm & "]"
                End If
                If chkInvType(0).Value = vbChecked Then
                    frmTxt$ = frmTxt$ & "AND  {waitlist_rpt_view.inv_type} IN ['AF','AR']"
                End If
                If chkInvType(1).Value = vbChecked Then
                    frmTxt$ = frmTxt$ & "AND  NOT({waitlist_rpt_view.inv_type} IN ['AF','AR'])"
                End If
                frmGrpTxt$ = ""
                ReDim param(0)
                ReDim sort(0)
                ReDim subfrmTxt(0)
                rptName = gRPTDIR & "wait_rpt.rpt"
                rptTitle = "Waitlist Report"
            End If
            Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
        End If
         If chkSingle.Value = vbChecked Then 'if single status waitlist report selected
            ReDim param(4)
            If Len(pTour) = 0 Then
                param(1) = CStr(0)
            Else
                param(1) = CStr(pTour)
            End If
            param(2) = CInt(pOffice)
            param(3) = CInt(pDept)
            param(4) = CInt(pSeason)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            rptName = gRPTDIR & "wait_rpt_single.rpt"
            rptTitle = "Single Waitlist Report"
            Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
         
        End If
    Case 2:     'cancel
        Unload Me
    End Select
        
End Sub

Private Sub Form_Load()
    Dim txtSQL$

    With Me.ctlGetOfficeDept1
        .ConnectionString = gDB.ConnectionString
        .SelectAllEnabled(0) = False
        .ClearSelections 0
        .SetToChecked 0, gUser_office_ID
        .ClearSelections 1
        .SetToChecked 1, gUser_department_ID
    End With

    'load status box
    lstStatus.clear
    lstStatus.AddItem "All"
    lstStatus.ItemData(lstStatus.NewIndex) = -1
    lstStatus.AddItem "On Request"
    lstStatus.ItemData(lstStatus.NewIndex) = 0
    lstStatus.AddItem "Confirmed"
    lstStatus.ItemData(lstStatus.NewIndex) = 1
    lstStatus.AddItem "Cancelled"
    lstStatus.ItemData(lstStatus.NewIndex) = 3
    lstStatus.AddItem "Waitlist"
    lstStatus.ItemData(lstStatus.NewIndex) = 4
    lstStatus.ListIndex = 3

    'load communication status  box
    lstComm.clear
    lstComm.AddItem "All"
    lstComm.ItemData(lstComm.NewIndex) = -1
    lstComm.AddItem "RF"
    lstComm.ItemData(lstComm.NewIndex) = 0
    lstComm.AddItem "SF"
    lstComm.ItemData(lstComm.NewIndex) = 1
    lstComm.AddItem "C"
    lstComm.ItemData(lstComm.NewIndex) = 2
    lstComm.AddItem "D"
    lstComm.ItemData(lstComm.NewIndex) = 3
    
    lstSupType.clear
    txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'CONTRACT TYPE' AND id NOT IN (0, 3, 6, 9, 11) ORDER BY description"
    Call LoadBox_wText(lstSupType, txtSQL$, 0, "(All)")
    lstSupType.Selected(0) = True
    cmbInvPool.clear
    txtSQL$ = "SELECT DISTINCT inventory_id, description FROM inventory WHERE allotment_id = '0' ORDER BY description"
    Call LoadBox_wText(cmbInvPool, txtSQL$, 0, vALL)
    cmbSeason.clear
    txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'season' AND id > 0 ORDER BY id"
    Call LoadBox(cmbSeason, txtSQL$, 0)
    optInv(0).Value = True
    chkInvType(0).Value = vbUnchecked
    chkInvType(1).Value = vbUnchecked
    
End Sub
Private Sub lstComm_Click()
    Dim i As Integer
    If lstComm.ListIndex = 0 Then
        For i = 1 To lstComm.ListCount - 1
            lstComm.Selected(i) = False
        Next i
    ElseIf lstComm.Selected(lstComm.ListIndex) = True And lstComm.Selected(0) = True Then
        lstComm.Selected(0) = False
    End If
End Sub
Private Sub lstStatus_Click()
    Dim i As Integer
    If lstStatus.ListIndex = 0 Then
        For i = 1 To lstStatus.ListCount - 1
            lstStatus.Selected(i) = False
        Next i
    ElseIf lstStatus.Selected(lstStatus.ListIndex) = True And lstStatus.Selected(0) = True Then
        lstStatus.Selected(0) = False
    End If
End Sub
Private Sub lstSupType_Click()
    Dim i As Integer
    If lstSupType.ListIndex = 0 Then
        For i = 1 To lstSupType.ListCount - 1
            lstSupType.Selected(i) = False
        Next i
    ElseIf lstSupType.Selected(lstSupType.ListIndex) = True And lstSupType.Selected(0) = True Then
        lstSupType.Selected(0) = False
    End If
End Sub
Private Sub lstTour_Click()
Dim i As Integer
'KC 29/12/2003 Mod 957, handle 'All' option
    
    If lstTour.ListIndex = 0 Then
        For i = 1 To lstTour.ListCount - 1
            lstTour.Selected(i) = False
        Next i
    ElseIf lstTour.Selected(lstTour.ListIndex) = True And lstTour.Selected(0) = True Then
        lstTour.Selected(0) = False
    End If
End Sub
Private Sub optInv_Click(Index As Integer)
    Dim i   As Integer
    Dim x   As String
    Dim nz  As Boolean
    
    x = UCase(Me.ctlGetOfficeDept1.GetSelectedOffices)
    If InStr(1, x, "NEW ZEALAND") > 0 Then
        nz = True
    Else
        nz = False
    End If
    Select Case Index:
    Case 0:  'if FIT
        Frame2(0).ZOrder 0
        Frame2(0).enabled = True
        For i = 0 To cmbInvPool.ListCount - 1
            'KC - change to allow FITNZ
            If nz Then 'New Zealand office
                If cmbInvPool.List(i) = "FITNZ" Then
                    Call ChooseItem(cmbInvPool, cmbInvPool.ItemData(i))
                    Exit For
                End If
            Else
                If cmbInvPool.List(i) = "FIT" Then
                    Call ChooseItem(cmbInvPool, cmbInvPool.ItemData(i))
                    Exit For
                End If
            End If
        Next i
        Frame2(0).enabled = False
        Frame2(1).enabled = False
    Case 1: 'if not specific INV Pool
        Frame2(0).ZOrder 0
        Frame2(0).enabled = False
        For i = 0 To cmbInvPool.ListCount - 1
            'KC - change to allow FITNZ
            If nz Then 'New Zealand office
                If cmbInvPool.List(i) = "FITNZ" Then
                    Call ChooseItem(cmbInvPool, cmbInvPool.ItemData(i))
                    Exit For
                End If
            Else
                If cmbInvPool.List(i) = "FIT" Then
                    Call ChooseItem(cmbInvPool, cmbInvPool.ItemData(i))
                    Exit For
                End If
            End If
        Next i
        Frame2(1).enabled = False
        Frame2(2).enabled = False
    Case 2: 'specific INV Pool
        Frame2(0).ZOrder 0
        Frame2(0).enabled = True
        Frame2(1).enabled = False
        Frame2(2).enabled = False
    Case 3: 'Tour
        Frame2(1).ZOrder 0
        Frame2(1).enabled = True
        Frame2(0).enabled = False
        Frame2(2).enabled = False
    Case 4: 'All
        Frame2(2).ZOrder 0
        Frame2(1).enabled = False
        Frame2(0).enabled = False
    End Select
End Sub

