VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmRooming 
   Caption         =   "Create Rooming List"
   ClientHeight    =   6600
   ClientLeft      =   75
   ClientTop       =   405
   ClientWidth     =   10155
   LinkTopic       =   "Form1"
   ScaleHeight     =   6600
   ScaleWidth      =   10155
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox cmbLocCountry 
      Height          =   315
      Left            =   3480
      TabIndex        =   13
      Tag             =   "country_id"
      Text            =   "cmbLocCountry"
      Top             =   3720
      Width           =   4215
   End
   Begin VB.ComboBox cmbLocState 
      Height          =   315
      Left            =   3480
      TabIndex        =   14
      Tag             =   "state_id"
      Text            =   "cmbLocState"
      Top             =   4200
      Width           =   2535
   End
   Begin VB.CheckBox chkRequest 
      Caption         =   "Include On Request Items"
      Height          =   255
      Left            =   3480
      TabIndex        =   16
      Top             =   5040
      Width           =   3255
   End
   Begin VB.CheckBox chkWait 
      Caption         =   "Include Waitlist Items"
      Height          =   255
      Left            =   3480
      TabIndex        =   17
      Top             =   5400
      Width           =   3255
   End
   Begin VB.CheckBox chkRelease 
      Caption         =   "Release allotment"
      Height          =   255
      Left            =   3480
      TabIndex        =   30
      Top             =   1080
      Width           =   2895
   End
   Begin VB.Frame Frame3 
      Caption         =   "Office"
      Height          =   975
      Left            =   5880
      TabIndex        =   27
      Top             =   1680
      Width           =   1575
      Begin VB.OptionButton optOffice 
         Caption         =   "Booking"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   29
         Top             =   600
         Width           =   1215
      End
      Begin VB.OptionButton optOffice 
         Caption         =   "Operating"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   28
         Top             =   240
         Width           =   1215
      End
   End
   Begin VB.CheckBox chkCnfOver 
      Caption         =   "Include Confirmed Over Allotment items"
      Height          =   255
      Left            =   3480
      TabIndex        =   15
      Top             =   4680
      Width           =   3255
   End
   Begin VB.CheckBox chk 
      Caption         =   "Generate Supplier Message"
      Height          =   255
      Left            =   3480
      TabIndex        =   18
      Top             =   6120
      Value           =   1  'Checked
      Width           =   2415
   End
   Begin VB.TextBox txtItem 
      Alignment       =   1  'Right Justify
      Height          =   315
      Left            =   8400
      TabIndex        =   12
      Top             =   3240
      Width           =   1575
   End
   Begin VB.Frame Frame2 
      Caption         =   "Create By:"
      Height          =   1215
      Left            =   240
      TabIndex        =   3
      Top             =   1680
      Width           =   1695
      Begin VB.OptionButton optDate 
         Caption         =   "Allotment Date"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   5
         Top             =   720
         Width           =   1455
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
      Left            =   3480
      TabIndex        =   7
      Text            =   "cmbDept"
      Top             =   720
      Width           =   3975
   End
   Begin VB.ComboBox cmbOffice 
      Height          =   315
      Left            =   3480
      TabIndex        =   6
      Text            =   "cmbOffice"
      Top             =   330
      Width           =   3975
   End
   Begin VB.Frame Frame1 
      Caption         =   "Rooming List"
      Height          =   1215
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   1695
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
      Left            =   7800
      TabIndex        =   19
      Top             =   6120
      Width           =   975
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Cancel"
      Height          =   375
      Index           =   1
      Left            =   9120
      TabIndex        =   20
      Top             =   6120
      Width           =   975
   End
   Begin VB.ComboBox cmbAllot 
      Height          =   315
      Left            =   3480
      TabIndex        =   11
      Text            =   "cmbAllot"
      Top             =   3240
      Width           =   4815
   End
   Begin VB.ComboBox cmbInvPool 
      Height          =   315
      Left            =   3480
      TabIndex        =   10
      Text            =   "cmbInvPool"
      Top             =   2760
      Width           =   4815
   End
   Begin MSComCtl2.DTPicker DTPick 
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "d MMM yyyy"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   3081
         SubFormatType   =   0
      EndProperty
      Height          =   375
      Index           =   1
      Left            =   3480
      TabIndex        =   9
      Top             =   2280
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   661
      _Version        =   393216
      CustomFormat    =   "dd MMM yyyy"
      Format          =   40304643
      CurrentDate     =   37456
   End
   Begin MSComCtl2.DTPicker DTPick 
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "d MMM yyyy"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   3081
         SubFormatType   =   0
      EndProperty
      Height          =   375
      Index           =   0
      Left            =   3480
      TabIndex        =   8
      Top             =   1800
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   661
      _Version        =   393216
      CustomFormat    =   "dd MMM yyyy"
      Format          =   40304643
      CurrentDate     =   37456
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Supplier Country"
      Height          =   255
      Index           =   25
      Left            =   1920
      TabIndex        =   32
      Top             =   3780
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Supplier State"
      Height          =   255
      Index           =   30
      Left            =   2040
      TabIndex        =   31
      Top             =   4260
      Width           =   1335
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000005&
      X1              =   0
      X2              =   10440
      Y1              =   5880
      Y2              =   5880
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000010&
      X1              =   0
      X2              =   10200
      Y1              =   5880
      Y2              =   5895
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Department:"
      Height          =   255
      Index           =   1
      Left            =   2280
      TabIndex        =   26
      Top             =   750
      Width           =   1095
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Office:"
      Height          =   255
      Index           =   0
      Left            =   2280
      TabIndex        =   25
      Top             =   360
      Width           =   1095
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Allotment/Sup ID:"
      Height          =   255
      Index           =   5
      Left            =   1920
      TabIndex        =   24
      Top             =   3300
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Inventory Pool:"
      Height          =   315
      Index           =   4
      Left            =   2160
      TabIndex        =   23
      Top             =   2760
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "End Date:"
      Height          =   255
      Index           =   3
      Left            =   2160
      TabIndex        =   22
      Top             =   2340
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Begin date:"
      Height          =   255
      Index           =   2
      Left            =   2280
      TabIndex        =   21
      Top             =   1860
      Width           =   1095
   End
End
Attribute VB_Name = "frmRooming"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub cmbAllot_Click()
Dim txtSQL$

    txtSQL$ = "Select supplier_id FROM dbo.inventory (nolock) where inventory.allotment_id = '" & cmbAllot.List(cmbAllot.ListIndex) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        txtItem = RECSET(0)("supplier_id")
    End If
    
End Sub

Private Sub cmbInvPool_Click()
Dim txtSQL$

    cmbAllot.clear
    
    txtSQL$ = "SELECT DISTINCT 0, allotment_id FROM dbo.inventory (nolock) WHERE inventory_id = " & cmbInvPool.ItemData(cmbInvPool.ListIndex) & " and allotment_id <> '0' ORDER BY allotment_id"
    Call LoadBox_wText(cmbAllot, txtSQL$, 0, vALL)
    
End Sub

Private Sub cmbLocCountry_Change()
    cmbLocState.clear
    cmbLocState.AddItem "[All]", 0
    cmbLocState.ListIndex = 0
End Sub

Private Sub cmbLocCountry_Click()
Dim txtSQL As String

    cmbLocState.clear
    cmbLocState.AddItem "[All]", 0
    cmbLocState.ListIndex = 0
    
    If cmbLocCountry.ListIndex < 0 Then Exit Sub
    txtSQL$ = "SELECT state_id, state_name FROM dbo.state (nolock) WHERE country_id = " & cmbLocCountry.ItemData(cmbLocCountry.ListIndex) & " ORDER BY state_name"
    Call LoadBox_wText(cmbLocState, txtSQL$, 0, "[All]")
    
End Sub

Private Sub cmbLocCountry_LostFocus()
    
    If Not ChooseText_Partial(cmbLocCountry, cmbLocCountry.Text) Then
        cmbLocCountry.ListIndex = 0
    End If
   
End Sub

Private Sub cmbLocState_LostFocus()

    If Not ChooseText_Partial(cmbLocState, cmbLocState.Text) Then
        cmbLocState.ListIndex = 0
    End If

End Sub

Private Sub cmbOffice_Click()
Dim txtSQL$

    txtSQL$ = "SELECT department_id, department FROM dbo.department (nolock) WHERE office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " and department_id > 0 ORDER BY Department"
    Call LoadBox(cmbDept, txtSQL, 0)
    
End Sub

Private Sub cmdMain_Click(Index As Integer)
Dim frmTxt$, frmGrpTxt$
Dim param() As String, sort() As String, subrpt() As String
Dim rptName, rptTitle
Dim stDate, EDate
Dim pInvPool As String, pAllot As String, pOffice As String, pDept As String, pType As String
Dim i As Integer, j As Integer

    Select Case Index:
    Case 0: 'Run Rooming List Report
        Call create_rmgList

    Case 1: 'Cancel
        Unload Me
    
    End Select
    
End Sub
Private Sub dtPick_LostFocus(Index As Integer)
    If Index = 0 Then
        Me.DTPick(1).Value = Format(Me.DTPick(0).Value, gDateFmt)
    End If
End Sub
Private Sub Form_Load()
Dim txtSQL$

    txtSQL$ = "SELECT DISTINCT inventory_id, description FROM dbo.inventory (nolock) WHERE allotment_id = '0'  ORDER BY description"
    Call LoadBox_wText(cmbInvPool, txtSQL$, 0, vALL)
    'Loading = False
    
    'load offices box
    txtSQL$ = "SELECT office_id, office_name FROM dbo.office (nolock) ORDER BY office_name"
    Call LoadBox_wText(cmbOffice, txtSQL$, 0, "[None]")
    txtSQL$ = "SELECT office_id FROM dbo.users (nolock) where usr_id = '" & FixQuote(gUSRID) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        Call ChooseItem(cmbOffice, RECSET(0)("office_id"))
    Else
        Call ChooseItem(cmbOffice, 0)
    End If
    
    'load departments box
    cmbDept.clear
    txtSQL$ = "SELECT department_id, department FROM dbo.department (nolock) WHERE office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & "ORDER BY department"
    Call LoadBox_wText(cmbDept, txtSQL$, 0, "[None]")
    txtSQL$ = "SELECT department_id FROM dbo.users (nolock) WHERE usr_id = '" & FixQuote(gUSRID) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then   'Office must have been retrieved from file
        Call ChooseItem(cmbDept, RECSET(0)("department_id"))
    Else
        Call ChooseItem(cmbDept, 0)
    End If
    
    optCutoff(1).Value = True
    optDate(0).Value = True
    optOffice(0).Value = True
        
    DTPick(0).Value = Now()
    DTPick(1).Value = Now()

    'Load Country
    txtSQL$ = "SELECT country_id, rtrim(country_name) FROM dbo.country (nolock) ORDER by country_name"
    Call LoadBox_wText(cmbLocCountry, txtSQL$, 0, vALL)
    
    'Load State
    cmbLocState.clear
    cmbLocState.AddItem "[All]", 0
    cmbLocState.ListIndex = 0
    
    Call InitForm(Me)
    
End Sub

Private Sub create_rmgList()
Dim txtSQL$
Dim stDate As String, EDate As String, pInvPool As String
Dim pAllot As String, pDate As String, pTour As String
Dim pGroup As String, pSupplier As String, pType As String
Dim pOffice As String, pDept As String
Dim j As Integer
Dim frmTxt$, frmGrpTxt$, subRptTxt$
Dim rptName As String, rptTitle As String
Dim param() As String, sort() As String, subrpt() As String
Dim email As String, subject As String, attach As String
Dim message As String
Dim supplier_list As String
Dim txtAddress$, txtName$
Dim batch_date As Date
Dim found As Boolean
Dim new_allot As Integer, curr_allot As Integer
Dim premsg As String
Dim cmd As New ADODB.Command
Dim pQtyString As String
Dim Brand As String

    found = False
    supplier_list = ""
    pInvPool = ""
    pAllot = ""
    pOffice = ""
    pDept = ""
    
    pOffice = cmbOffice.ItemData(cmbOffice.ListIndex)
    pDept = cmbDept.ItemData(cmbDept.ListIndex)
    
    If optCutoff(0).Value = True Then
        pType = 0
        premsg = "Preliminary "
    Else
        pType = 1
        premsg = "Final "
    End If
    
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
    
    'convert date formats to crystal rpts date format
    'Loop through inventory
    txtSQL$ = "SELECT distinct allotment_id, allotment_date, supplier_id, cutoff_type, release_action, release_type, release_no, final_release, current_allotment, allotment_sold, supplier_id, office_id, department_id, start_reporting "
    txtSQL$ = txtSQL$ & " FROM dbo.inventory_view (nolock) WHERE "
    txtSQL$ = txtSQL$ & " inventory_view.allotment_date >= inventory_view.begin_date"
    txtSQL$ = txtSQL$ & " AND inventory_view.allotment_date <= inventory_view.end_date"
'    txtSQL$ = txtSQL$ & " inventory_view.allotment_date >= inventory_view.release_begin_date"
'    txtSQL$ = txtSQL$ & " AND inventory_view.allotment_date <= inventory_view.release_end_date"

    If optDate(0).Value = True Then
        txtSQL$ = txtSQL$ & " AND allotment_date >= DATEADD(day, cutoff_days, '" & Format(DTPick(0).Value, gDateFmt) & "') AND allotment_date <= DATEADD(day, cutoff_days, '" & Format(DTPick(1).Value, gDateFmt) & "')"
    Else
        txtSQL$ = txtSQL$ & " AND allotment_date >= '" & Format(DTPick(0).Value, gDateFmt) & "' AND allotment_date <= '" & Format(DTPick(1).Value, gDateFmt) & "'"
    End If

    txtSQL$ = txtSQL$ & " AND cutoff_type = " & pType & " AND inventory_id IN (" & pInvPool & ")"
    If Len(pAllot) > 0 Then
        txtSQL$ = txtSQL$ & " AND allotment_id IN (" & pAllot & ")"
    End If
    'txtSQL$ = txtSQL$ & " AND allotment_sold > 0 "
    If optOffice(0).Value = True Then
        txtSQL$ = txtSQL$ & " AND office_id = " & pOffice & " AND department_id = " & pDept
    Else 'force office to be Hampton and Tour Services
         txtSQL$ = txtSQL$ & " AND office_id = 1 AND department_id = 16"
    End If
       
    If cmbLocCountry.ListIndex > 0 Then
         txtSQL$ = txtSQL$ & " AND country_id = " & cmbLocCountry.ItemData(cmbLocCountry.ListIndex)
    End If
       
    If cmbLocState.ListIndex > 0 Then
         txtSQL$ = txtSQL$ & " AND state_id = " & cmbLocState.ItemData(cmbLocState.ListIndex)
    End If
       
    'If Confirmed Over Allotment items are not included,
    'impose pool_quantity condition
    'If chkRequest.Value = Unchecked Then
    '    txtSQL$ = txtSQL$ & " AND allotment_sold > 0 "
    'End If
   
    If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
    'Loop through tours
        Do While Not RECSET(1).EOF
            If RECSET(1)("allotment_sold") > 0 Or chkRequest.Value = vbChecked Or chkCnfOver.Value = vbChecked Then
                txtSQL$ = "SELECT distinct tour_id, tour_desc, group_id, allotment_id, allotment_date, final_release, current_allotment, allotment_sold FROM dbo.rooming_list_view_TESTKC (nolock) WHERE allotment_id = '" & RECSET(1)("allotment_id") & "' AND allotment_date = '" & RECSET(1)("allotment_date") & "'"
                If pDept <> 57 Then
                    txtSQL$ = txtSQL$ & " AND allotment_status <> 'C'"
                End If
                pQtyString = "(1"
                If chkRequest.Value = vbChecked Then
                    pQtyString = pQtyString & ",0"
                End If
                'Check include waitlist flag
                If chkCnfOver.Value = vbChecked Then
                    pQtyString = pQtyString & ",2"
                End If
                If chkWait.Value = vbChecked Then
                    pQtyString = pQtyString & ",4"
                End If
                pQtyString = pQtyString & ")"
                txtSQL$ = txtSQL$ & " AND pool_quantity  IN " & pQtyString
                If optOffice(1).Value = True Then
                'if by booking office, check there are bookings
                    txtSQL$ = txtSQL$ & " AND bkg_office = '" & cmbOffice.ItemData(cmbOffice.ListIndex) & "'"
                    txtSQL$ = txtSQL$ & " AND bkg_dept = '" & cmbDept.ItemData(cmbDept.ListIndex) & "'"
                End If
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    Do While Not RECSET(0).EOF
                        found = True
                        'Setup selection criteria for Crystal Report
                        pDate = "Date(" & Year(RECSET(0)("allotment_date")) & ", " & Month(RECSET(0)("allotment_date")) & ", " & day(RECSET(0)("allotment_date")) & ")"
                        frmTxt$ = ""
                        frmGrpTxt$ = ""
                        
                        'Setup parameters for Crystal Report
                        ReDim subrpt(0)
                        ReDim param(12)
                        param(1) = CDbl(gOffID)
                        If optOffice(0).Value = True Then
                            param(2) = CDbl(pOffice)
                            param(3) = CDbl(pDept)
                            param(4) = CDbl(0)
                            param(5) = CDbl(0)
                        Else
                            param(2) = CDbl(0)
                            param(3) = CDbl(0)
                            param(4) = CDbl(pOffice)
                            param(5) = CDbl(pDept)
                        End If
                        param(6) = CDbl(RECSET(0)("tour_id"))
                        param(7) = CDbl(RECSET(0)("group_id"))
                        param(8) = CStr(RECSET(0)("allotment_id"))
                        param(9) = CStr(Format(RECSET(0)("allotment_date"), gDateFmt))
                        param(10) = CDbl(RECSET(1)("supplier_id"))
                        param(11) = "1"
                        'KC Mod 1401, 28 June 2007
                        'Check include waitlist flag
'                        If chkRequest.Value = Unchecked Then
'                            param(11) = CStr("0,1,4")
'                        Else
'                            param(11) = CStr("0,1,2,4")
'                        End If
                        If chkRequest.Value = checked Then
                            param(11) = param(11) & ",0"
                        End If
                        If chkCnfOver.Value = checked Then
                            param(11) = param(11) & ",2"
                        End If
                        If chkWait.Value = checked Then
                            param(11) = param(11) & ",4"
                        End If
                        param(11) = CStr(param(11))
                        param(12) = CDbl(pType)
                        
                        ReDim sort(0)
                        
                        'Create and save Crystal Report
                        If optOffice(0).Value = True Then
                            rptName = gRPTDIR & "list_rooming.rpt"
                        Else 'by bkg office
                            rptName = gRPTDIR & "list_rooming.rpt"
                        End If
                        rptTitle = "Rooming List"
                        email = ""
                        subject = ""
                        
                        attach = "R" & RECSET(0)("tour_id") & "_" & RECSET(0)("group_id") & "_" & Format(RECSET(1)("allotment_date"), gDateFmt) & "_" & RECSET(1)("allotment_id") & "_" & Format(Now(), "dMMMyyyyhhmmss") & ".rtf"
                        
                        If chk.Value = vbChecked Then
                            Call SaveReport(rptTitle, rptName, frmTxt$, param(), sort(), frmGrpTxt$, subrpt(), email, subject, attach)
                            'KC 12/12/2002 - update inventory_detail with new release_action.
                            
                            'Create message to supplier
                            'email or fax address - use same code as request messages
                            txtSQL$ = "SELECT rtrim(replace(name, '(AWP)', '')) as name, reservation_email, reservation_fax, country_id FROM dbo.supplier (nolock) WHERE supplier_id = " & RECSET(1)("supplier_id")
                            If ATTEMPT(3, QUERY, txtSQL$, False) > 0 Then
                                message = ""
                                If Len(Format(RECSET(3)("reservation_email"))) > 1 Then
                                    txtAddress$ = "SMTP:" & Format(RECSET(3)("reservation_email"))
                                Else
                                    If Not vb6IsNull(RECSET(3)("reservation_fax")) Then
                                        txtAddress$ = "fax:@" & RECSET(3)("reservation_fax")
                                    End If
                                End If
                                txtName$ = FixQuote(Format(RECSET(3)("name")))
                                'KC Mod 2062, 28 June 2007
                                'Use tour code  in subject rather than hotel name
                                'subject = premsg & "Rooming List for " & RECSET(3)("name") & " for " & Format(RECSET(1)("allotment_date"), gDateFmt)
                                
                                'Insert the All Ways Travel brand name
                                Brand = ""
                                If pOffice = 20 Then
                                    txtSQL$ = "SELECT upper(description) as description FROM dbo.lookup (nolock) WHERE type = 'BRAND TYPE' AND id = 18"
                                    If ATTEMPT(4, QUERY, txtSQL$, False) > 0 Then
                                        Brand = Trim(RECSET(4)("description")) & " "
                                    End If
                                End If
                                
                                subject = Brand & premsg & "Rooming List for " & RECSET(0)("tour_desc") & " for " & Format(RECSET(1)("allotment_date"), gDateFmt)
                                
                                 'get user name
                                 'get user company
                                'include fax server address
                                txtSQL$ = "SELECT first_name + ' ' + last_name as user_name, company_name, a.office_name, a.office_id, a.department_id, department, a.fax, phone, a.address_1, a.address_2, a.address_3, rtrim(a.city) as city, a.zip, a.state_name, a.country_name, fax_address FROM dbo.users (nolock), dbo.company (nolock), dbo.department_view (nolock) as a WHERE usr_id = '" & FixQuote(gUSRID) & "' AND users.company_code = company.company_code AND users.department_id = a.department_id"
                                If ATTEMPT(2, QUERY, txtSQL$, True) > 0 Then
                                     If Left(txtAddress$, 3) = "fax" Then
                                        If Len(RECSET(2)("fax_address")) > 0 Then
                                            txtAddress$ = "SMTP:" & RECSET(2)("fax_address")
                                            'subject has already been inserted above
                                            'subject = premsg & "Rooming List for " & RECSET(3)("name") & " for " & Format(RECSET(1)("allotment_date"), gDateFmt)
                                            message = "::p=high"
                                            message = message & vbCr & vbLf & "::Reservation Manager," & Trim(Left(RECSET(3)("name"), 28))
                                            message = message & "," & RECSET(3)("reservation_fax")
                                        Else
                                            message = "<~company=" & RECSET(3)("name") & "><~attention=Reservation Manager><~ref=Rooming List for " & RECSET(3)("name") & " for " & Format(RECSET(1)("allotment_date"), gDateFmt) & " ><~sender=" & RECSET(2)("user_name") & ">"
                                            message = message & "<~priority=20>"
                                        End If
                                    End If
                                    message = message & vbCr & vbLf & vbCr & vbLf & vbCr & vbLf & "Please find attached " & premsg & "Rooming List for " & RECSET(3)("name") & " for " & Format(RECSET(1)("allotment_date"), gDateFmt)
                                    
                                    If Not (RECSET(1)("office_id") = 8 And (RECSET(1)("department_id") = 57 Or RECSET(1)("department_id") = 59)) And RECSET(1)("office_id") <> 18 And RECSET(1)("office_id") <> 19 Then
                                        message = message & vbCr & vbLf & vbCr & vbLf
                                        
                                        If RECSET(1)("office_id") = 14 Then
                                            'Topdeck Office
                                            message = message & "VENDOR: For payment, please retain this advice and forward with your Tax Invoice to: Topdeck Tours Pty Ltd, PO Box 10306, Adelaide Street, BRISBANE QLD 4000 AUSTRALIA or email to accounts@topdeck.travel or fax to +61 7 3041 8199."
                                        Else
                                            message = message & "VENDOR: For payment, please retain this advice and forward with your Tax Invoice to: Australian Pacific Touring, PO Box 850, MOORABBIN VIC 3189 AUSTRALIA or email to accpay@aptouring.com.au or fax to +61 3 8526 1780."
                                        End If
                                        
                                        message = message & "  Please note: any amendments to this advice (additional bookings or cancellations) should also be provided with your invoice."
                                    End If
                                    
                                    message = message & vbCr & vbLf & vbCr & vbLf & "Thanks & Regards,"
                                    message = message & vbCr & vbLf & vbCr & vbLf & RECSET(2)("user_name")
                                    'Connections Office
                                    If RECSET(2)("office_id") = 14 Then
                                        message = message & vbCr & vbLf & RECSET(2)("office_name") & vbCr & vbLf & RECSET(2)("department")
                                    ElseIf RECSET(2)("office_id") = 8 And (RECSET(2)("department_id") = 57 Or RECSET(2)("department_id") = 59) Then  'Topdeck Travel
                                        message = message & vbCr & vbLf & "Topdeck Travel" & vbCr & vbLf & RECSET(2)("department")
                                    ElseIf RECSET(2)("office_id") = 3 And (RECSET(2)("department_id") = 58) Then   'Billy Can/Sahara
                                        'KC Mod 2163, 5 Oct 2006
                                        'message = message & vbCr & vbLf & "Billy Can/Sahara Adventures" & vbCr & vbLf & RECSET(2)("department")
                                        message = message & vbCr & vbLf & "Intrepid Connections" & vbCr & vbLf & RECSET(2)("department")
                                    ElseIf RECSET(2)("office_id") = 18 Then   'Captain's Choice
                                        message = message & vbCr & vbLf & "The Captain's Choice Tour" & vbCr & vbLf & RECSET(2)("department")
                                    ElseIf RECSET(2)("office_id") = 19 Then   'GW Travel Limited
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
                                
                                message = FixQuote(message)
                                
                                txtSQL$ = "INSERT INTO dbo.message (trip_id, message_id, supplier_id, creation_date, usr_id, message_subject, message_content, message_code, message_status, recipient_name, recipient_address, message_source, attachment_name) Values (" & RECSET(1)("supplier_id") & ", " & CDbl(GetId("MESSAGE")) & ", " & RECSET(1)("supplier_id") & ", convert(datetime,GETDATE(),1), '" & FixQuote(gUSRID) & "', '" & FixQuote(subject) & "', '" & FixQuote(message) & "', 1, 'Pending', '" & txtName$ & "', '" & txtAddress$ & "', 'S', '" & attach & "')"
                                If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                                    Call MsgBox("Failed to create message for Supplier# " & RECSET(1)("supplier_id"), vbOKOnly, "Warning")
                                End If
                            End If
                        Else
                            Call ViewReport(rptTitle, rptName, frmTxt$, param(), sort(), frmGrpTxt$, subrpt())
                        End If
                        'Loop to next item
                        RECSET(0).MoveNext
                    Loop
                    frmTxt$ = ""
                    'setup parameters - should be release date
                    ReDim param(6)
                'Else

                End If
            End If
            
            'if no final rooming list run yet
            'if release indicator on and
            'if final cutoff and run by operating office
            'and generate message and release type is 'R'
            'and selection by release date, enact final release
            'KC Mod 2672, 30 Jun 2008
            'Remove check for search type by release or allotment
            'If RECSET(1)("final_release") = 0 And chkRelease.Value = vbChecked And RECSET(1)("cutoff_type") = 1 And optOffice(0).Value = True And RECSET(1)("release_action") = "R" And optDate(0).Value = True And chk.Value = vbChecked Then
            If RECSET(1)("final_release") = 0 And chkRelease.Value = vbChecked And RECSET(1)("cutoff_type") = 1 And optOffice(0).Value = True And RECSET(1)("release_action") = "R" And chk.Value = vbChecked Then
                 new_allot = RECSET(1)("current_allotment")
                 'Release will leave a specific quantity of rooms */
                 If RECSET(1)("release_type") = "#" Then
                     If (RECSET(1)("current_allotment") - (RECSET(1)("release_no") * 100)) > RECSET(1)("allotment_sold") Then
                         new_allot = (RECSET(1)("release_no") * 100) + RECSET(1)("allotment_sold")
                     Else
                         new_allot = RECSET(1)("current_allotment")
                     End If
                 'Release type = %, will leave a number of rooms as a percentage of the allotment still available */
                 Else
                     new_allot = RECSET(1)("current_allotment") - ((RECSET(1)("current_allotment") - RECSET(1)("allotment_sold")) * RECSET(1)("release_no"))
                 End If
                 txtSQL$ = "UPDATE inventory_detail SET current_allotment = " & new_allot & ", allotment_status = 'R', final_release = 1, rep_release = " & RECSET(1)("start_reporting") & " WHERE allotment_id = '" & RECSET(1)("allotment_id") & "' AND allotment_date = '" & RECSET(1)("allotment_date") & "' AND allotment_status <> 'C'"
                 If ATTEMPT(2, TRANSACTION, txtSQL$, True) <= 0 Then
                     'Do not Halt the process. Do Nothing!
                     'Continue to process next allotments in the list
                 End If
                 If RECSET(1)("allotment_sold") = 0 And RECSET(1)("current_allotment") > 0 And (pDept = 16 Or pDept = 53) Then
                    'save current allotment in temp_release_allot table
                    txtSQL$ = "INSERT INTO dbo.temp_release_allot VALUES ('" & RECSET(1)("allotment_id") & "', '" & RECSET(1)("allotment_date") & "', " & RECSET(1)("current_allotment") & ", " & RECSET(1)("supplier_id") & ", " & pOffice & ", " & pDept & ", '" & Now() & "')"
                    If ATTEMPT(2, TRANSACTION, txtSQL$, True) <= 0 Then
                        Call MsgBox("Failed to create Final release message for " & RECSET(1)("allotment_id") & " dated " & RECSET(1)("allotment_date") & ".", vbOKOnly, "Warning")
                    Else
                        txtSQL$ = "exec dbo.usp_create_f_release_msg '" & RECSET(1)("allotment_id") & "', '" & RECSET(1)("allotment_date") & "', " & RECSET(1)("current_allotment") & ""
                        If ATTEMPT(2, TRANSACTION, txtSQL$, True) <= 0 Then
                            Call MsgBox("Failed to create Final release message for " & RECSET(1)("allotment_id") & " dated " & RECSET(1)("allotment_date") & ".", vbOKOnly, "Warning")
                        End If
                    End If
                 End If
             End If
            RECSET(1).MoveNext
        Loop    'next inventory item
'    Else    'no inventory found
'        Call MsgBox("No items were found", vbOKOnly, GetAppTitle)
    End If
    
    If found = False Then
        Call MsgBox("No items were found", vbOKOnly, GetAppTitle)
    End If
    
End Sub

Private Sub Form_Resize()

   Call ResizeMe(Me)
   
End Sub

Private Sub optCutoff_Click(Index As Integer)

    Select Case Index
    Case 0
        chkRelease.Value = vbUnchecked
        chkRelease.enabled = False
    Case 1
        chkRelease.enabled = True
    End Select
End Sub

Private Sub optOffice_Click(Index As Integer)


    If Index = 0 Then
        cmbInvPool.enabled = True
    Else
        Call ChooseItem(cmbInvPool, 11)
        cmbInvPool.enabled = False
    End If

End Sub
