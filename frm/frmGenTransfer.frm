VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmGenTransfer 
   Caption         =   "Generate Transfer"
   ClientHeight    =   4620
   ClientLeft      =   75
   ClientTop       =   405
   ClientWidth     =   8985
   LinkTopic       =   "Form1"
   ScaleHeight     =   4620
   ScaleWidth      =   8985
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      Height          =   285
      Index           =   5
      Left            =   3600
      MaxLength       =   50
      TabIndex        =   24
      Tag             =   "cutoff_days"
      Top             =   3720
      Width           =   4740
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      Height          =   285
      Index           =   4
      Left            =   3600
      MaxLength       =   50
      TabIndex        =   22
      Tag             =   "cutoff_days"
      Top             =   3375
      Width           =   4755
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "..."
      Height          =   255
      Left            =   8400
      TabIndex        =   21
      Top             =   3390
      Width           =   375
   End
   Begin MSComctlLib.ProgressBar ProgressBar1 
      Height          =   255
      Left            =   120
      TabIndex        =   20
      Top             =   4200
      Visible         =   0   'False
      Width           =   4335
      _ExtentX        =   7646
      _ExtentY        =   450
      _Version        =   393216
      Appearance      =   1
   End
   Begin VB.CheckBox chkRelease 
      Caption         =   "Release allotment"
      Height          =   255
      Left            =   3600
      TabIndex        =   19
      Top             =   1320
      Width           =   1935
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Print Report"
      Height          =   375
      Index           =   2
      Left            =   4920
      TabIndex        =   18
      Top             =   4200
      Width           =   1215
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Cancel"
      Height          =   375
      Index           =   1
      Left            =   7800
      TabIndex        =   17
      Top             =   4200
      Width           =   975
   End
   Begin VB.Frame Frame2 
      Caption         =   "Create by:"
      Height          =   1335
      Left            =   240
      TabIndex        =   12
      Top             =   1920
      Width           =   1935
      Begin VB.OptionButton optDate 
         Caption         =   "Transfer Date"
         Height          =   375
         Index           =   1
         Left            =   240
         TabIndex        =   16
         Top             =   600
         Width           =   1575
      End
      Begin VB.OptionButton optDate 
         Caption         =   "Release Date"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   15
         Top             =   240
         Width           =   1455
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Cutoff Type:"
      Height          =   1335
      Left            =   240
      TabIndex        =   11
      Top             =   360
      Width           =   1935
      Begin VB.OptionButton optCutoff 
         Caption         =   "Final"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   14
         Top             =   720
         Width           =   1455
      End
      Begin VB.OptionButton optCutoff 
         Caption         =   "Preliminary"
         Height          =   375
         Index           =   0
         Left            =   240
         TabIndex        =   13
         Top             =   240
         Width           =   1335
      End
   End
   Begin VB.ComboBox cmbDept 
      Height          =   315
      Left            =   3600
      TabIndex        =   8
      Text            =   "cmbDept"
      Top             =   960
      Width           =   3855
   End
   Begin VB.ComboBox cmbOffice 
      Height          =   315
      Left            =   3600
      TabIndex        =   7
      Text            =   "cmbOffice"
      Top             =   480
      Width           =   3855
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Run"
      Height          =   375
      Index           =   0
      Left            =   6480
      TabIndex        =   6
      Top             =   4200
      Width           =   975
   End
   Begin MSComCtl2.DTPicker DTPicker2 
      Height          =   375
      Left            =   3600
      TabIndex        =   2
      Top             =   2505
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   661
      _Version        =   393216
      CustomFormat    =   "dd MMM yyyy"
      Format          =   40304643
      CurrentDate     =   37497
   End
   Begin VB.ComboBox cmbCity 
      Height          =   315
      Left            =   3600
      TabIndex        =   0
      Top             =   2970
      Width           =   3855
   End
   Begin MSComCtl2.DTPicker DTPicker1 
      Height          =   375
      Left            =   3600
      TabIndex        =   4
      Top             =   2040
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   661
      _Version        =   393216
      CustomFormat    =   "dd MMM yyyy"
      Format          =   40304643
      CurrentDate     =   37497
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Caption         =   "Third Party:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   11
      Left            =   2160
      TabIndex        =   25
      Tag             =   "1"
      Top             =   3720
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Caption         =   "Supplier:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   7
      Left            =   2160
      TabIndex        =   23
      Tag             =   "1"
      Top             =   3390
      Width           =   1335
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000005&
      X1              =   0
      X2              =   9000
      Y1              =   4080
      Y2              =   4080
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000003&
      X1              =   0
      X2              =   9000
      Y1              =   4065
      Y2              =   4080
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Department:"
      Height          =   255
      Index           =   4
      Left            =   2280
      TabIndex        =   10
      Top             =   960
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Office:"
      Height          =   255
      Index           =   3
      Left            =   2280
      TabIndex        =   9
      Top             =   480
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "From:"
      Height          =   255
      Index           =   1
      Left            =   2280
      TabIndex        =   5
      Top             =   2100
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "To:"
      Height          =   255
      Index           =   2
      Left            =   2280
      TabIndex        =   3
      Top             =   2565
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "City:"
      Height          =   255
      Index           =   0
      Left            =   2280
      TabIndex        =   1
      Top             =   3000
      Width           =   1215
   End
End
Attribute VB_Name = "frmGenTransfer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim txtSQL$
Dim Loading As Boolean
Dim cmbCityLoad As Boolean

Private Sub cmbCity_KeyPress(KeyAscii As Integer)
Dim txtSQL$
    If KeyAscii = 13 Then
        If cmbCity.ListIndex >= 0 Then Exit Sub
        If Len(Trim$(cmbCity.Text)) <= 0 Then Exit Sub
        txtSQL$ = "select city_id, city_name from city_view WHERE city_name like '" & FixQuote(Trim$(cmbCity.Text)) & "%' order by city_name"
        Call LoadBox_wText(cmbCity, txtSQL$, 0, vALL)
        If cmbCity.ListCount > 1 Then
            cmbCity.ListIndex = 1
        End If
    End If
End Sub
    Private Sub cmbCity_LostFocus()
    'If Loading Then Exit Sub
    If cmbCity.ListIndex >= 0 Then Exit Sub
    If Len(Trim$(cmbCity.Text)) <= 0 Then Exit Sub
    txtSQL$ = "select city_id, city_name from city_view WHERE city_name like '" & FixQuote(Trim$(cmbCity.Text)) & "%' order by city_name"
    Call LoadBox_wText(cmbCity, txtSQL$, 0, vALL)
    If cmbCity.ListCount > 1 Then
        cmbCity.ListIndex = 1
    End If
End Sub
Private Sub cmbOffice_Click()
    'load departments box
    cmbDept.clear
    txtSQL$ = "SELECT department_id, department FROM department where office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & "ORDER BY department"
    Call LoadBox_wText(cmbDept, txtSQL$, 0, "[None]")
    txtSQL$ = "SELECT  department_id FROM users where usr_id = '" & FixQuote(gUSRID) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then   'Office must have been retrieved from file
        Call ChooseItem(cmbDept, RECSET(0)("department_id"))
    Else
        Call ChooseItem(cmbDept, 0)
    End If
End Sub
Private Sub cmdMain_Click(Index As Integer)
    Select Case Index:
    Case 0:
        Call create_transfer
    Case 1:
        Unload Me
    Case 2:
        Call create_report
    End Select
End Sub

Private Sub cmdSearch_Click()
Dim txtSQL$

    LoadVBForm frmFindRefSel
    gCHANGE = False
    frmFindRefSel.opt(7).Value = True
    frmFindRefSel.optRef(1).Value = True
    frmFindRefSel.Show vbModal
    If gCHANGE = True Then
        lbl(7).Tag = frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.row)
        txtSQL$ = "SELECT '(' + convert(varchar(10), s.supplier_id) + ') ' + s.name as name, isnull('(' + convert(varchar(10), t.supplier_id) + ') ' + t.name, '') as third_party, s.city_id, c.city_name FROM supplier s LEFT JOIN city c ON s.city_id = c.city_id LEFT JOIN supplier t ON s.third_party_id = t.supplier_id WHERE s.supplier_id = " & lbl(7).Tag
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            txtItem(4).Text = RECSET(0)("name") & ", " & RECSET(0)("city_name")
            txtItem(5).Text = RECSET(0)("third_party")
        End If
    End If
    Unload frmFindRefSel
    Set frmFindRefSel = Nothing
        
End Sub

Private Sub DTPicker1_LostFocus()
    Me.DTPicker2.Value = Format(Me.DTPicker1.Value, gDateFmt)
End Sub
Private Sub Form_Load()
Dim txtSQL$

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
    
    cmbCity.clear
    cmbCity.AddItem vALL
    cmbCity.ItemData(cmbCity.NewIndex) = 0
    cmbCity.ListIndex = 0
    lbl(7).Tag = 0
    
    optCutoff(1).Value = True
    optDate(0).Value = True
    
    DTPicker1.Value = Now()
    DTPicker2.Value = Now()

    cmbCityLoad = False

End Sub
Private Sub create_transfer()

    Dim txtSQL$
    Dim frmTxt$, frmGrpTxt$, subRptTxt$
    Dim txtAddress$, txtName$
    
    Dim stDate          As String
    Dim EDate           As String
    Dim pInvPool        As String
    Dim pAllot          As String
    Dim pDate           As String
    Dim pTour           As String
    Dim pGroup          As String
    Dim pSupplier       As String
    Dim pType           As String
    Dim pOffice         As String
    Dim pDept           As String
    Dim j               As Integer
    Dim rptName         As String
    Dim rptTitle        As String
    Dim param()         As String
    Dim sort()          As String
    Dim subrpt()        As String
    Dim email           As String
    Dim subject         As String
    Dim attach          As String
    Dim message         As String
    Dim supplier_list   As String
    Dim batch_date      As Date
    Dim found           As Boolean
    Dim pCity           As String
    Dim new_allot       As Integer
    Dim curr_allot      As Integer
    Dim cmd             As ADODB.Command
    Dim tRS             As ADODB.Recordset
    Dim procMode        As Integer
    Dim aSts            As Long
    Dim rCnt            As Long
    Dim Brand           As String
    
    On Error GoTo CT_ERR
    
    found = False
    supplier_list = ""
    pCity = ""
    pOffice = ""
    pDept = ""
    
    SetMousePointer vb6Hourglass
    
    pOffice = cmbOffice.ItemData(cmbOffice.ListIndex)
    pDept = cmbDept.ItemData(cmbDept.ListIndex)
    
    If optCutoff(0).Value = True Then
        pType = 0
    Else
        pType = 1
    End If
 
    'get city
    If cmbCity.ListIndex > -1 Then
        pCity = pCity & "," & cmbCity.ItemData(cmbCity.ListIndex)
    End If
    pCity = mId(pCity, 2, Len(pCity))
    
    'convert date formats to crystal rpts date format

     If optDate(0).Value = True Then 'release date
        txtSQL$ = "usp_TransferRelease"
        If cmbCity.ListIndex < 1 Then pCity = -1
        Set cmd = SetSQLStoredProc(txtSQL$, gDB, _
            "@office", pOffice, _
            "@dept", pDept, _
            "@city", pCity, _
            "@supplier", lbl(7).Tag, _
            "@srelease", Format(DTPicker1.Value, "dd mmm yyyy"), _
            "@erelease", Format(DTPicker2.Value, "dd mmm yyyy"))
        cmd.CommandTimeout = 120
        Set RECSET(0) = cmd.Execute
        If Not RECSET(0).EOF Then
            Set tRS = RECSET(0).Clone
            tRS.MoveLast
            aSts = tRS.RecordCount
            Set tRS = Nothing
        Else
            aSts = 0
        End If
    Else
        'txtSQL$ = "SELECT distinct allotment_id, allotment_date, city_id, supplier_id, cutoff_type, release_type, release_no, release_action, final_release, current_allotment, allotment_sold FROM transfer_list_view WHERE "
        'txtSQL$ = txtSQL$ & " office_id = " & pOffice & " AND department_id = " & pDept
        'txtSQL$ = txtSQL$ & " AND allotment_date >= '" & Format(DTPicker1.Value, gDateFmt) & "' AND allotment_date < DATEADD(day, 1, '" & Format(DTPicker2.Value, gDateFmt) & "')"  ' AND city_id IN (" & pCity & ")"
        'If cmbCity.ListIndex > 0 Then
        '    txtSQL$ = txtSQL$ & " AND city_id IN (" & pCity & ")"
        'End If
        'txtSQL$ = txtSQL$ & " AND supplier_type = 2"
        'aSts = ATTEMPT(0, QUERY, txtSQL$, True)
        txtSQL$ = "usp_TransferAllot"
        If cmbCity.ListIndex < 1 Then pCity = -1
        Set cmd = SetSQLStoredProc(txtSQL$, gDB, _
            "@office", pOffice, _
            "@dept", pDept, _
            "@city", pCity, _
            "@supplier", lbl(7).Tag, _
            "@srelease", Format(DTPicker1.Value, "dd mmm yyyy"), _
            "@erelease", Format(DTPicker2.Value, "dd mmm yyyy"))
        cmd.CommandTimeout = 120
        Set RECSET(0) = cmd.Execute
        If Not RECSET(0).EOF Then
            Set tRS = RECSET(0).Clone
            tRS.MoveLast
            aSts = tRS.RecordCount
            Set tRS = Nothing
        Else
            aSts = 0
        End If
    End If

    rCnt = 0
    If aSts > 0 Then
        With Me.ProgressBar1
            .Min = 0
            .Max = aSts
            .Value = 1
            .Visible = True
        End With
        Do Until RECSET(0).EOF
            rCnt = rCnt + 1
            Me.ProgressBar1.Value = rCnt
            If RECSET(0)("cutoff_type") = pType Then
                found = True
                'Setup selection criteria for Crystal Report
                pDate = "Date(" & Year(RECSET(0)("allotment_date")) & ", " & Month(RECSET(0)("allotment_date")) & ", " & day(RECSET(0)("allotment_date")) & ")"
                frmTxt$ = ""
                frmGrpTxt$ = ""
                
                'Setup parameters for Crystal Report
                ReDim subrpt(0)
                ReDim param(7)
                param(1) = CDbl(pType)
                param(2) = CDbl(pOffice)
                param(3) = CDbl(pDept)
                param(4) = CDbl(RECSET(0)("city_id"))
                param(5) = CDbl(RECSET(0)("supplier_id"))
                param(6) = Format(RECSET(0)("allotment_date"), gDateFmt)
                param(7) = CStr(RECSET(0)("allotment_id"))
                
                ReDim sort(0)
                
                'Create and save Crystal Report
                rptName = gRPTDIR & "transfer supplier.rpt"
                rptTitle = "Transfer Supplier"
                email = ""
                subject = ""
                'KCCHANGE
                attach = "T" & RECSET(0)("city_id") & "_" & RECSET(0)("supplier_id") & "_" & Format(RECSET(0)("allotment_date"), gDateFmt) & "_" & RECSET(0)("allotment_id") & "_" & Format(Now(), "dMMMyyyyhhmmss") & ".rtf"

                Call SaveReport(rptTitle, rptName, frmTxt$, param(), sort(), frmGrpTxt$, subrpt(), email, subject, attach)

                'Create message to supplier
                'email or fax address - use same code as request messages
                'KC Mod 1812
                'Add res message contact as preferred contact
                'txtSQL$ = "SELECT name, res_msg_contact, reservation_email, reservation_fax FROM supplier WHERE supplier_id = " & RECSET(0)("supplier_id")
                txtSQL$ = "SELECT rtrim(replace(name, '(AWP)', '')) as name, reservation_email, reservation_fax, country_id FROM supplier WHERE supplier_id = " & RECSET(0)("supplier_id")
                If ATTEMPT(3, QUERY, txtSQL$, False) > 0 Then
                    If Len(Format(RECSET(3)("reservation_email"))) > 1 Then
                    'If Len(Format(RECSET(3)("res_msg_contact"))) > 1 Then
                    '    If IsNumeric(Format(RECSET(3)("res_msg_contact"))) Then
                    '        txtAddress$ = "fax:@" & Format(RECSET(3)("reservation_email"))
                    '    Else
                    '        txtAddress$ = "SMTP:" & Format(RECSET(3)("reservation_email"))
                    '    End If
                    'ElseIf Len(Format(RECSET(3)("reservation_email"))) > 1 Then
                        txtAddress$ = "SMTP:" & Format(RECSET(3)("reservation_email"))
                    Else
                        If Not vb6IsNull(RECSET(3)("reservation_fax")) Then
                            txtAddress$ = "fax:@" & RECSET(3)("reservation_fax")
                        End If
                    End If
                    txtName$ = FixQuote(Format(RECSET(3)("name")))
                     'get user name
                     'get user company
                    txtSQL$ = "SELECT first_name + ' ' + last_name as user_name, company_name, a.office_name, a.office_id, a.department_id, department, a.fax, phone, a.address_1, a.address_2, a.address_3, rtrim(a.city) as city, a.zip, a.state_name, a.country_name, fax_address FROM users, company, department_view as a WHERE usr_id = '" & FixQuote(gUSRID) & "' AND users.company_code = company.company_code AND users.department_id = a.department_id"
                    If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                        'include fax server address
                        
                        'Insert the All Ways Travel brand name
                        Brand = ""
                        If pOffice = 20 Then
                            txtSQL$ = "SELECT upper(description) as description FROM dbo.lookup (nolock) WHERE type = 'BRAND TYPE' AND id = 18"
                            If ATTEMPT(4, QUERY, txtSQL$, False) > 0 Then
                                Brand = Trim(RECSET(4)("description")) & " "
                            End If
                        End If
                        
                        subject = Brand & "Transfer List for " & Format(RECSET(0)("allotment_date"), gDateFmt)
                        message = ""
                         If Left(txtAddress$, 3) = "fax" Then
                            If Len(RECSET(1)("fax_address")) > 0 Then
                                txtAddress$ = "SMTP:" & RECSET(1)("fax_address")
                                'subject = "Transfer List for " & Format(RECSET(0)("allotment_date"), gDateFmt)
                                message = "::p=high"
                                message = message & vbCr & vbLf & "::Reservation Manager," & Trim(Left(RECSET(3)("name"), 28))
                                message = message & "," & RECSET(3)("reservation_fax")
                            Else
                                message = "<~company=" & RECSET(3)("name") & "><~attention=Reservation Manager><~ref=Transfer List for " & Format(RECSET(0)("allotment_date"), gDateFmt) & " ><~sender=" & RECSET(1)("user_name") & ">"
                                message = message & "<~priority=20>"
                            End If
                        End If
                        message = message & vbCr & vbLf & vbCr & vbLf & vbCr & vbLf & "Please find attached Transfer List for " & RECSET(3)("name") & " for " & Format(RECSET(0)("allotment_date"), gDateFmt)
                        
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
                        message = message & vbCr & vbLf & vbCr & vbLf & RECSET(1)("user_name")
                        'Connections Office
                        If RECSET(1)("office_id") = 14 Then
                            message = message & vbCr & vbLf & RECSET(1)("office_name") & vbCr & vbLf & RECSET(1)("department")
                        ElseIf RECSET(1)("office_id") = 8 And (RECSET(1)("department_id") = 57 Or RECSET(1)("department_id") = 59) Then  'Top Deck Travel
                            message = message & vbCr & vbLf & "Top Deck Travel" & vbCr & vbLf & RECSET(1)("department")
                        ElseIf RECSET(1)("office_id") = 3 And (RECSET(1)("department_id") = 58) Then   'Billy Can/Sahara
                            'KC Mod 2163, 5 Oct 2006
                            'message = message & vbCr & vbLf & "Billy Can/Sahara Adventures" & vbCr & vbLf & RECSET(1)("department")
                            message = message & vbCr & vbLf & "Intrepid Connections" & vbCr & vbLf & RECSET(1)("department")
                        ElseIf RECSET(1)("office_id") = 18 Then
                            message = message & vbCr & vbLf & "The Captain's Choice Tour" & vbCr & vbLf & RECSET(1)("department")
                        ElseIf RECSET(1)("office_id") = 19 Then
                            message = message & vbCr & vbLf & "GW Travel Limited" & vbCr & vbLf & RECSET(1)("department")
                        Else
                            message = message & vbCr & vbLf & RECSET(1)("company_name") & vbCr & vbLf & RECSET(1)("department")
                        End If
                        message = message & vbCr & vbLf & "Phone: " & RECSET(1)("phone")
                        message = message & vbCr & vbLf & "Fax: " & RECSET(1)("fax")
                        message = message & vbCr & vbLf & vbCr & vbLf & RECSET(1)("address_1")
                        If Len(RECSET(1)("address_2")) > 0 Then
                            message = message & vbCr & vbLf & RECSET(1)("address_2")
                        End If
                        If Len(RECSET(1)("address_3")) > 0 Then
                            message = message & vbCr & vbLf & RECSET(1)("address_3")
                        End If
                        message = message & vbCr & vbLf & RECSET(1)("city") & "   " & RECSET(1)("state_name") & "   " & RECSET(1)("zip")
                        'message = message & vbCr & vbLf & RECSET(1)("state_name")
                        message = message & vbCr & vbLf & RECSET(1)("country_name")
                    End If
                    
                    'message = FixQuote(message)
                    
                    txtSQL$ = "INSERT INTO message (trip_id, message_id, supplier_id, creation_date, usr_id, message_subject, message_content, message_code, message_status, recipient_name, recipient_address, message_source, attachment_name) Values (" & RECSET(0)("supplier_id") & ", " & CDbl(GetId("MESSAGE")) & ", " & RECSET(0)("supplier_id") & ", convert(datetime,GETDATE(),1), '" & FixQuote(gUSRID) & "', '" & FixQuote(subject) & "', '" & FixQuote(message) & "', 1, 'Pending', '" & txtName$ & "', '" & txtAddress$ & "', 'S', '" & attach & "')"
                    If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                        SetMousePointer vb6Default
                        Exit Sub
                    End If
                End If
    
            End If
            'if no final rooming list run yet
            'if release indicator on and
            'if final cutoff and run by operating office
            'and generate message and release type is 'R'
            'and selection by release date, enact final release
            'KC Mod 2672, 30 Jun 2008
            'Remove check for search type by release or allotment
            'If RECSET(0)("final_release") = 0 And chkRelease.Value = vbChecked And RECSET(0)("cutoff_type") = 1 And RECSET(0)("release_action") = "R" And optDate(0).Value = True Then
            If RECSET(0)("final_release") = 0 And chkRelease.Value = vbChecked And RECSET(0)("cutoff_type") = 1 And RECSET(0)("release_action") = "R" Then
                 new_allot = RECSET(0)("current_allotment")
                 'Release will leave a specific quantity of rooms */
                 If RECSET(0)("release_type") = "#" Then
                     If (RECSET(0)("current_allotment") - (RECSET(0)("release_no") * 100)) > RECSET(0)("allotment_sold") Then
                         new_allot = (RECSET(0)("release_no") * 100) + RECSET(0)("allotment_sold")
                     Else
                         new_allot = RECSET(0)("current_allotment")
                     End If
                 'Release type = %, will leave a number of rooms as a percentage of the allotment still available */
                 Else
                     new_allot = RECSET(0)("current_allotment") - ((RECSET(0)("current_allotment") - RECSET(0)("allotment_sold")) * RECSET(0)("release_no"))
                 End If
                 txtSQL$ = "UPDATE inventory_detail SET current_allotment = " & new_allot & ", allotment_status = 'R', final_release = 1 WHERE allotment_id = '" & RECSET(0)("allotment_id") & "' AND allotment_date = '" & RECSET(0)("allotment_date") & "' AND allotment_status <> 'C'"
                 If ATTEMPT(2, TRANSACTION, txtSQL$, True) <= 0 Then
                     SetMousePointer vb6Default
                     Exit Sub
                 End If
             End If
            'Loop to next item
            RECSET(0).MoveNext
        Loop
    End If
    
    Me.ProgressBar1.Visible = False
    
    If found = False Then
        MsgBox "No items were found", vbOKOnly, GetAppTitle
    Else
        If rCnt > 0 Then
            MsgBox "Completed.", vbInformation, GetAppTitle
        End If
    End If
    GoTo CT_END
CT_END:
    Me.ProgressBar1.Visible = False
    Set cmd = Nothing
    SetMousePointer vb6Default
    Exit Sub
CT_ERR:
    SetMousePointer vb6Default
    Ehandler Err.Number, Err.Description
    GoTo CT_END
End Sub

Private Sub create_report()
Dim txtSQL$
Dim frmTxt$, frmGrpTxt$ ', subfrmtxt$
Dim rptName As String, rptTitle As String
Dim param() As String, sort() As String, subfrmTxt() As String
Dim stDate As String
Dim EDate As String
Dim pOffice As String, pDept As String, pCity As String
    
    frmTxt$ = ""
    frmGrpTxt = ""
    pOffice = cmbOffice.ItemData(cmbOffice.ListIndex)
    pDept = cmbDept.ItemData(cmbDept.ListIndex)

    'If optCutoff(0).Value = True Then
    '    pType = 0
    'Else
    '    pType = 1
    'End If
 
    'get city
    If cmbCity.ListIndex > 0 Then
        pCity = pCity & "," & cmbCity.ItemData(cmbCity.ListIndex)
    End If
    pCity = mId(pCity, 2, Len(pCity))

    ReDim sort(0)
    ReDim subfrmTxt(0)
    ReDim param(0)
        frmTxt$ = ""
    'convert date formats to crystal rpts date format
    stDate = "Date(" & Year(DTPicker1.Value) & ", " & Month(DTPicker1.Value) & ", " & day(DTPicker1.Value) & ")"
    EDate = "Date(" & Year(DTPicker2.Value) & ", " & Month(DTPicker2.Value) & ", " & day(DTPicker2.Value) & ")"
        
    If optDate(0).Value = True Then 'if release date
        frmTxt$ = "{inventory_view.allotment_date} >= " & stDate & " + {inventory_view.cutoff_days} AND"
        frmTxt$ = frmTxt$ & " {inventory_view.allotment_date} <= " & EDate & "  + {inventory_view.cutoff_days}"
    Else 'if transfer date
        frmTxt$ = frmTxt$ & "{inventory_view.allotment_date} >= " & stDate & " AND {inventory_view.allotment_date} <= " & EDate
    End If
        If cmbCity.ListIndex > 0 Then
            frmTxt$ = frmTxt$ & " AND {inventory_view.city_id} IN  [" & pCity & "]"
        End If
        frmTxt$ = frmTxt & " AND {inventory_view.office_id} in [" & pOffice & "]"
        frmTxt$ = frmTxt & " AND {inventory_view.department_id} in [" & pDept & "]"

        ReDim param(5)
        param(1) = Format(DTPicker1.Value, gDateFmt)
        param(2) = Format(DTPicker2.Value, gDateFmt)
        param(3) = Trim$(cmbCity.Text)
        param(4) = CDbl(pOffice)
        param(5) = CDbl(pDept)
        rptTitle = "Transfer Release Report"
        rptName = gRPTDIR & "curr_inv_contract.rpt"
        
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())

End Sub

