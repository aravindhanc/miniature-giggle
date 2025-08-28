VERSION 5.00
Begin VB.Form frmRptCust 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Reports"
   ClientHeight    =   5385
   ClientLeft      =   60
   ClientTop       =   915
   ClientWidth     =   7245
   ClipControls    =   0   'False
   ForeColor       =   &H00000000&
   Icon            =   "Frmrptcust.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   5385
   ScaleWidth      =   7245
   ShowInTaskbar   =   0   'False
   Tag             =   "Company"
   Begin VB.OptionButton optsum 
      Caption         =   "Summary Only"
      Height          =   195
      Index           =   1
      Left            =   3720
      TabIndex        =   12
      Top             =   2520
      Width           =   1575
   End
   Begin VB.OptionButton optsum 
      Caption         =   "Include Detail"
      Height          =   195
      Index           =   0
      Left            =   1920
      TabIndex        =   11
      Top             =   2520
      Width           =   1575
   End
   Begin VB.Frame fraRpt 
      Caption         =   "Select a Report"
      Height          =   735
      Left            =   120
      TabIndex        =   18
      Top             =   120
      Width           =   6945
      Begin VB.OptionButton optRpt 
         Caption         =   "Customer List"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   22
         Top             =   240
         Value           =   -1  'True
         Width           =   1455
      End
      Begin VB.OptionButton optRpt 
         Caption         =   "Labels (3 x 10)"
         Height          =   255
         Index           =   1
         Left            =   1935
         TabIndex        =   21
         Top             =   240
         Width           =   1455
      End
      Begin VB.OptionButton optRpt 
         Caption         =   "Supplier List"
         Height          =   255
         Index           =   3
         Left            =   5520
         TabIndex        =   20
         Top             =   240
         Width           =   1215
      End
      Begin VB.OptionButton optRpt 
         Caption         =   "Labels (2 x 5)"
         Height          =   255
         Index           =   2
         Left            =   3720
         TabIndex        =   19
         Top             =   240
         Width           =   1455
      End
   End
   Begin VB.ComboBox cmbSort 
      Height          =   315
      Left            =   2010
      Style           =   2  'Dropdown List
      TabIndex        =   15
      Top             =   4320
      Width           =   4095
   End
   Begin VB.Frame fraCriteria 
      Caption         =   "Search Criteria"
      Height          =   1455
      Left            =   120
      TabIndex        =   0
      Top             =   960
      Width           =   6945
      Begin VB.ComboBox cmbSearch 
         Height          =   315
         Left            =   1080
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   240
         Width           =   4260
      End
      Begin VB.OptionButton optCrit 
         Caption         =   "Or"
         Height          =   375
         Index           =   1
         Left            =   5700
         TabIndex        =   8
         Top             =   480
         Width           =   615
      End
      Begin VB.OptionButton optCrit 
         Caption         =   "And"
         Height          =   375
         Index           =   0
         Left            =   5700
         TabIndex        =   7
         Top             =   240
         Value           =   -1  'True
         Width           =   735
      End
      Begin VB.CommandButton btnOpt 
         Caption         =   "Add Criteria"
         Height          =   375
         Left            =   5580
         TabIndex        =   9
         Top             =   960
         Width           =   1215
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         DataField       =   "SIC"
         DataSource      =   "DataCtl(0)"
         ForeColor       =   &H00000000&
         Height          =   285
         Index           =   1
         Left            =   3300
         TabIndex        =   4
         Top             =   600
         Width           =   2040
      End
      Begin VB.ComboBox cmb 
         Height          =   315
         Left            =   1080
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   960
         Width           =   4260
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         DataField       =   "SIC"
         DataSource      =   "DataCtl(0)"
         ForeColor       =   &H00000000&
         Height          =   285
         Index           =   0
         Left            =   1080
         TabIndex        =   3
         Top             =   600
         Width           =   2040
      End
      Begin VB.Label Lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Select:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   5
         Top             =   960
         Width           =   735
      End
      Begin VB.Label Lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "From / To:"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   2
         Top             =   600
         Width           =   855
      End
   End
   Begin VB.ListBox lstCrit 
      Height          =   1425
      Left            =   120
      TabIndex        =   13
      Top             =   2760
      Width           =   6945
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "&Close"
      Height          =   375
      Index           =   2
      Left            =   5835
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   4920
      Width           =   1215
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "&Run Report"
      Height          =   375
      Index           =   0
      Left            =   4515
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   4920
      Width           =   1215
   End
   Begin VB.Label Lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Sort Report By:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   3
      Left            =   810
      TabIndex        =   14
      Top             =   4320
      Width           =   1095
   End
   Begin VB.Label Lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Selected Criteria:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   6
      Left            =   120
      TabIndex        =   10
      Top             =   2520
      Width           =   1815
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Run Report"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu optmnu 
         Caption         =   "&Add Criteria"
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Delete Criteria"
         Index           =   1
      End
   End
End
Attribute VB_Name = "frmRptCust"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.
'~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
' pgh 1.12.2005 - The "PL" mode doesn't
' appear to be used anymore. Can we delete
' all code relating to it or will it come back?
'~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~

Private Code() As String
Private Crit() As Integer
Dim Loading As Integer

Private Sub btnopt_Click()
    
    Call optmnu_Click(0)
    
End Sub

Private Sub cmbSearch_Click()
Dim txtSQL$, mode, defaultTxt
    
    'pgh 5.12.2005 mod827
    mode = -1    'Determines which input boxes to enable
    cmb.clear
    txtItem(0).MaxLength = 0
    defaultTxt = ""
    
    If frarpt.Tag = "C" Then
        Select Case cmbSearch.ListIndex
        Case 0:
            mode = 0
            cmbSearch.Tag = "name"
            
        Case 1:
            mode = 2
            cmbSearch.Tag = "agency_chain_code"
            txtSQL = "select id, description from lookup where id > 0 and type = 'AGENCY CHAIN' order by description"
            
        Case 2:
            mode = 0
            cmbSearch.Tag = "IATA_number"
            
        Case 3:
            mode = 1
            cmbSearch.Tag = "state"
            txtItem(0).MaxLength = 2
            
        Case 4:
            mode = 0
            cmbSearch.Tag = "zip"
            
        Case 5:
            mode = 1
            cmbSearch.Tag = "city"
            
        Case 6:
            mode = 2
            cmbSearch.Tag = "country_id"
            txtSQL = "SELECT DISTINCT country_id, RTRIM(country_name) FROM country ORDER by RTRIM(country_name)"
            
        Case 7:
            mode = 2
            cmbSearch.Tag = "customer_code"
            txtSQL = "SELECT id, description FROM lookup WHERE type = 'CUSTOMER' AND id > 0 ORDER BY description"
                
        Case 8:
            mode = 2
            cmbSearch.Tag = "agency_code"
            txtSQL = "SELECT id, description FROM lookup WHERE type = 'AGENT TYPE' AND id > 0 ORDER BY description"
            
        Case 9:
            mode = 2
            cmbSearch.Tag = "agency_subtype_code"
            txtSQL = "select id, description from lookup where id > 0 and type = 'AGENT SUB TYPE' order by description"
            
        Case 10:
            mode = 2
            cmbSearch.Tag = "market_code"
            txtSQL = "select id, description from lookup where id > 0 and type = 'CUSTOMER MARKET' order by description"
                
        Case 11:
            mode = 2
            cmbSearch.Tag = "commission_code"
            txtSQL = "SELECT id, description FROM lookup WHERE type = 'COMMISSION TYPE' AND id > 0 ORDER BY description"
            
        Case 12:
            mode = 2
            cmbSearch.Tag = "currency_code"
            txtSQL = "SELECT DISTINCT 1, currency_code + ' - ' + description FROM curr ORDER by currency_code + ' - ' + description"
            
        Case 13:
            mode = 2
            cmbSearch.Tag = "agency_status_code"
            txtSQL = "select id, description from lookup where id > 0 and type = 'AGENT STATUS' order by description"
            
        Case 14:
            mode = 2
            cmbSearch.Tag = "partner_class_apt"
            txtSQL = "select id, description from lookup where id > 0 and type = 'PARTNER CLASS' order by description"
            defaultTxt = "NONE"
                
        End Select
    ElseIf frarpt.Tag = "PL" Then
        Select Case cmbSearch.ListIndex
            Case 0: 'all
                txtItem(0).enabled = False
                txtItem(1).enabled = False
                txtItem(0).Text = ""
                txtItem(1).Text = ""
                lbl(2).enabled = False
                lbl(0).enabled = False
                cmb.enabled = False
                
            Case 1: 'departure date
                mode = 0
                cmbSearch.Tag = "start_date"

            Case 2: 'State
                mode = 1
                cmbSearch.Tag = "state"
                txtItem(0).MaxLength = 2
                
            Case 3: 'zip
                mode = 1
                cmbSearch.Tag = "zip"
                txtItem(0).MaxLength = 6
            
            Case 4: 'future Destination
                mode = 2
                cmbSearch.Tag = "future_dest"
                txtSQL = "SELECT DISTINCT country_id, country_name FROM country INNER JOIN pax_profile ON country.country_id = pax_profile.future_dest Order BY country_name"
                fraCriteria.Refresh

        End Select
    Else
        Select Case cmbSearch.ListIndex
        Case 0:
            mode = 0
            cmbSearch.Tag = "name"
        
        Case 1:
            mode = 2
            txtSQL = "SELECT city_id, city_name FROM city WHERE city_id > 0 ORDER BY city_name"
            cmbSearch.Tag = "city_id"
            
        End Select
    End If
    
    Select Case mode
    Case 0:     'Enable Both TextBoxes
        txtItem(0).enabled = True
        txtItem(1).enabled = True
        txtItem(0).Text = ""
        txtItem(1).Text = ""
        lbl(2).enabled = True
        lbl(0).enabled = False
        cmb.enabled = False
    
    Case 1:     'Enable One TextBox
        txtItem(0).enabled = True
        txtItem(1).enabled = False
        txtItem(0).Text = ""
        txtItem(1).Text = ""
        lbl(2).enabled = True
        lbl(0).enabled = False
        cmb.enabled = False
    
    Case 2:     'Enable ComboBox
        txtItem(0).enabled = False
        txtItem(1).enabled = False
        txtItem(0).Text = ""
        txtItem(1).Text = ""
        lbl(2).enabled = False
        lbl(0).enabled = True
        cmb.enabled = True
        If Len(defaultTxt) > 0 Then
            Call LoadBox_wText(cmb, txtSQL, 0, defaultTxt)
        Else
            Call LoadBox(cmb, txtSQL, 0)
        End If
            
    End Select
End Sub

Private Sub cmbSort_Click()
    
    If frarpt.Tag = "C" Then
        Select Case cmbSort.ListIndex
        Case 0:
            cmbSort.Tag = "name"
        Case 1:
            cmbSort.Tag = "agency_chain_code"
        Case 2:
            cmbSort.Tag = "IATA_number"
        Case 3:
            cmbSort.Tag = "state"
        Case 4:
            cmbSort.Tag = "zip"
        Case 5:
            cmbSort.Tag = "city"
        Case 6:
            cmbSort.Tag = "country_id"
        Case 7:
            cmbSort.Tag = "customer_code"
        Case 8:
            cmbSort.Tag = "agency_code"
        Case 9:
            cmbSort.Tag = "agency_subtype_code"
        Case 10:
            cmbSort.Tag = "market_code"
        Case 11:
            cmbSort.Tag = "commission_code"
        Case 12:
            cmbSort.Tag = "currency_code"
        Case 13:
            cmbSort.Tag = "agency_status_code"
        Case 14:
            cmbSort.Tag = "partner_class_apt"
        End Select
        
    ElseIf frarpt.Tag = "S" Then
        Select Case cmbSort.ListIndex
        Case 0:
            cmbSort.Tag = "name"
        Case 1:
            cmbSort.Tag = "city_id"
        End Select
        
    End If
    
End Sub


Private Sub cmdMain_Click(Index As Integer)

    Call flemnu_Click(Index)

End Sub

Private Sub flemnu_Click(Index As Integer)
Dim i As Long
Dim frmTxt$, sRptSearch$
Dim txt$
Dim stDate As String
Dim endDate As String
Dim str1 As String
Dim str2 As String
Dim frmGrpTxt$
Dim sort() As String
Dim subfrmTxt() As String
Dim param() As String
Dim rptTitle As String
Dim rptName As String

    Select Case Index
    Case 0:   'Run report
        If frarpt.Tag <> "PL" And cmbSearch.ListIndex <> 0 Then
            If lstCrit.ListCount <= 0 Then Exit Sub
        End If
        frmTxt$ = ""
        frmGrpTxt = ""
                       
        'pgh 5.12.2005 mod827
        'Build frmTxt$ String from criteria.
        For i = 0 To lstCrit.ListCount - 1
            lstCrit.ListIndex = i
            txt$ = Trim$(Right$(lstCrit.List(i), Len(lstCrit.List(i)) - InStr(lstCrit.List(i), "=")))
            
            If i > 0 Then
                If Crit(i + 1) = 0 Then
                    frmTxt$ = frmTxt$ & " AND "
                ElseIf Crit(i + 1) = 1 Then
                    frmTxt$ = frmTxt$ & " OR "
                End If
            Else
                frmTxt$ = "("
            End If
            
            If frarpt.Tag = "PL" And Code(i + 1) = "start_date" Then    'Check for Pax List Dates Field
                If InStr(lstCrit.List(i), "-") > 0 Then
                    str1 = CDate(Trim$(Left$(txt$, InStr(txt$, " - ") - 1)))
                    str2 = CDate(Trim$(Right$(txt$, Len(txt$) - InStr(txt$, "-"))))
                    frmTxt$ = frmTxt$ & "{trip_header_view." & Code(i + 1) & "} in '" & Format$(str1, "YYYYMMDD") & "' to '" & Format$(str2, "YYYYMMDD") & "'"
                Else
                    frmTxt$ = frmTxt$ & "{trip_header_view." & Code(i + 1) & "} = '" & Format$(CDate(txt$), "YYYYMMDD") & "'"
                End If
            Else
                If frarpt.Tag = "C" Then
                    frmTxt$ = frmTxt$ & "{customer_view." & Code(i + 1) & "}"
                ElseIf frarpt.Tag = "PL" Then
                    frmTxt$ = frmTxt$ & "{pax_profile." & Code(i + 1) & "}"
                Else
                    frmTxt$ = frmTxt$ & "{supplier_view." & Code(i + 1) & "}"
                End If
                
                If InStr(lstCrit.List(i), "-") > 0 And lstCrit.ItemData(i) < 0 Then
                    frmTxt$ = frmTxt$ & " in '" & Trim$(Left$(txt$, InStr(txt$, " - ") - 1)) & "' to '" & Trim$(Right$(txt$, Len(txt$) - InStr(txt$, "-"))) & "'"
                ElseIf InStr(lstCrit.List(i), "-") <= 0 And lstCrit.ItemData(i) < 0 Then
                    frmTxt$ = frmTxt$ & " like '" & FixQuote(txt$) & "*'"
                Else
                    If frarpt.Tag = "C" And Code(i + 1) = "currency_code" Then
                        frmTxt$ = frmTxt$ & " = '" & Trim$(Left$(txt$, InStr(txt$, " - ") - 1)) & "'"
                    Else
                        frmTxt$ = frmTxt$ & " = " & lstCrit.ItemData(i)
                    End If
                End If
            End If
            
        Next i
        
        If frmTxt$ <> "" Then
            frmTxt$ = frmTxt$ & ")"
        End If
        
        ReDim subfrmTxt(0)
        
        If frarpt.Tag = "C" Then
            If lbl(2).Tag = 1 Then
                If frmTxt <> "" Then
                    frmTxt$ = frmTxt$ & " AND " & lbl(3).Tag
                Else
                    frmTxt$ = lbl(3).Tag
                End If
                sRptSearch$ = ""
                For i = 0 To lstCrit.ListCount - 1
                    sRptSearch$ = sRptSearch$ & lstCrit.List(i) & " "
                Next i
                ReDim param(10)
                param(1) = Trim$(frmRptCustAct.cmbComp.Text)
                param(2) = Format(frmRptCustAct.txtItem(0).Text, gDateFmt)
                param(3) = Format(frmRptCustAct.txtItem(1).Text, gDateFmt)
                param(4) = Trim$(frmRptCustAct.cmbMrkt.Text)
                param(5) = Trim$(frmRptCustAct.cmbStatus.Text)
                param(6) = Trim$(frmRptCustAct.cmbMin.Text)
                param(7) = Trim$(frmRptCustAct.txtItem(2))
                param(8) = Trim$(frmRptCustAct.txtItem(3).Text)
                param(9) = Trim$(frmRptCustAct.txtItem(4).Text)
                param(10) = sRptSearch$
                ReDim sort(0)
                frmGrpTxt = ""
                Select Case lbl(6).Tag
                Case 0:
                    If optsum(0).Value = True Then
                        rptTitle = "Customer Activity Report - Departure Date"
                        rptName = gRPTDIR & "cust_trip_dep.rpt"
                    Else
                        rptTitle = "Customer Activity Report - Departure Date (Summary)"
                        rptName = gRPTDIR & "cust_trip_dep_Sum.rpt"
                    End If
                Case 1:
                    If optsum(0).Value = True Then
                        rptTitle = "Customer Activity Report - Creation Date"
                        rptName = gRPTDIR & "cust_trip_creation.rpt"
                    Else
                        rptTitle = "Customer Activity Report - Creation Date (Summary)"
                        rptName = gRPTDIR & "cust_trip_creation_Sum.rpt"
                    End If
                End Select
        
                If optRpt(0).Tag > 0 Then
                    Select Case frmRptCustAct.cmbMin.ListIndex
                    Case 0:
                        frmGrpTxt = "Sum({trip_header_view.totPrice}, {customer_view.customer_id}) >= " & optRpt(0).Tag
                    Case 1:
                        frmGrpTxt = "Sum({trip_header_view.totComm}, {customer_view.customer_id}) >= " & optRpt(0).Tag
                    Case 2:
                        frmGrpTxt = "Sum({trip_header_view.totRec}, {customer_view.customer_id}) >= " & optRpt(0).Tag
                    End Select
                End If
                If optRpt(1).Tag > 0 Then
                    If Trim$(Len(frmGrpTxt)) > 1 Then
                        frmGrpTxt = frmGrpTxt & " AND Count({trip_header_view.trip_id}, {customer_view.customer_id}) >= " & optRpt(1).Tag
                    Else
                        frmGrpTxt = "Count({trip_header_view.trip_id}, {customer_view.customer_id}) >= " & optRpt(1).Tag
                    End If
                End If
                If optRpt(2).Tag > 0 Then
                    If Trim$(Len(frmGrpTxt)) > 1 Then
                        frmGrpTxt = frmGrpTxt & " AND Count({trip_header_view.trip_id}, {customer_view.customer_id}) >= " & optRpt(2).Tag
                    Else
                        frmGrpTxt = "Count({trip_header_view.trip_id}, {customer_view.customer_id}) >= " & optRpt(2).Tag
                    End If
                End If
                If optRpt(3).Tag = "" Then
                    optRpt(3).Tag = 0
                End If
                If optRpt(3).Tag > 0 Then
                    If Trim$(Len(frmGrpTxt)) > 1 Then
                        frmGrpTxt = frmGrpTxt & " AND Sum({pax_count_view.pax_count}, {customer_view.customer_id}) >= " & optRpt(3).Tag
                    Else
                        frmGrpTxt = "Sum({pax_count_view.pax_count}, {customer_view.customer_id}) >= " & optRpt(3).Tag
                    End If
                End If
                
            ElseIf lbl(2).Tag = 0 Then
                ReDim sort(1)
                sort(1) = "customer_view." & cmbSort.Tag
                
                If optRpt(0).Value = True Then
                    sRptSearch$ = ""
                    For i = 0 To lstCrit.ListCount - 1
                        sRptSearch$ = sRptSearch$ & lstCrit.List(i) & " "
                    Next i
                    ReDim param(2)
                    param(1) = sRptSearch$
                    param(2) = Trim$(cmbSort.Text)
                    rptTitle = "Customer List Report"
                    rptName = gRPTDIR & "customer.rpt"
                ElseIf optRpt(1).Value = True Then
                    rptTitle = "Customer Mailing Labels"
                    rptName = gRPTDIR & "cust_lbl.rpt"
                ElseIf optRpt(2).Value = True Then
                    rptTitle = "Customer Mailing Labels"
                    rptName = gRPTDIR & "cust_lbl2.rpt"
                End If
            End If
            
        ElseIf frarpt.Tag = "PL" Then
            rptTitle = "Direct Passengers List"
            rptName = gRPTDIR & "pax_lbl.rpt"
            
        Else
            rptTitle = "Supplier Report"
            rptName = gRPTDIR & "supplier.rpt"
            
            ReDim sort(1)
            sort(1) = "supplier_view." & cmbSort.Tag
            
            sRptSearch$ = ""
            For i = 0 To lstCrit.ListCount - 1
                sRptSearch$ = sRptSearch$ & lstCrit.List(i) & " "
            Next i
            ReDim param(2)
            param(1) = sRptSearch$
            param(2) = Trim$(cmbSort.Text)
            
        End If
                       
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    Case 2:   'close
        Unload Me
    
    End Select

End Sub

Private Sub Form_Activate()
Dim txtSQL$
Dim itemArray()
Dim i As Integer

    If Loading Then
        
        ReDim Code(0)
        ReDim Crit(0)
        
        If frarpt.Tag = "C" Then
            ReDim itemArray(14)
            itemArray(0) = "Name"
            itemArray(1) = "Agency Chain"
            itemArray(2) = "IATA #"
            itemArray(3) = "State"
            itemArray(4) = "Zip"
            itemArray(5) = "City"
            itemArray(6) = "Country"
            itemArray(7) = "Customer Type"
            itemArray(8) = "Agent Type"
            itemArray(9) = "Agent Sub-Type"
            itemArray(10) = "Customer Market"
            itemArray(11) = "Commission Type"
            itemArray(12) = "Default Currency"
            itemArray(13) = "Agent Status"
            itemArray(14) = "Partner Class"
            
            optRpt(0).enabled = True
            optRpt(2).enabled = True
            optRpt(3).enabled = False
            
            If lbl(2).Tag = 0 Then
                cmbSort.enabled = True
                lbl(3).enabled = True
                optRpt(1).enabled = True
            Else
                cmbSort.enabled = False
                lbl(3).enabled = False
                optRpt(1).enabled = False
            End If
        ElseIf frarpt.Tag = "PL" Then
            ReDim itemArray(4)
            itemArray(0) = "All"
            itemArray(1) = "Departure Date"
            itemArray(2) = "State"
            itemArray(3) = "Zip"
            itemArray(4) = "Future Destination"
           
            optRpt(0).enabled = False
            optRpt(1).Value = True
            optRpt(2).enabled = False
            optRpt(3).enabled = False
            
            cmbSort.enabled = False
            lbl(3).enabled = False
           
        Else
            ReDim itemArray(1)
            itemArray(0) = "Name"
            itemArray(1) = "City"
            
            optRpt(0).enabled = False
            optRpt(1).enabled = False
            optRpt(2).enabled = False
            optRpt(3).Value = True
            
        End If
        
        
        With cmbSearch
            .clear
            For i = 0 To UBound(itemArray)
                .AddItem itemArray(i)
            Next i
            .Tag = itemArray(0)
            .ListIndex = 0
        End With
        
        If frarpt.Tag <> "PL" Then
            With cmbSort
                .clear
                For i = 0 To UBound(itemArray)
                    .AddItem itemArray(i)
                Next i
                .Tag = itemArray(0)
                .ListIndex = 0
            End With
        End If
        
        lbl(0).enabled = False
        cmb.enabled = False
        lstCrit.clear
        
        optsum(0).Value = True
        Loading = False
    End If
    
    fraCriteria.Refresh
    
End Sub

Private Sub Form_Load()
    Loading = True
End Sub
Private Sub optmnu_Click(Index As Integer)
Dim i As Integer
Dim j As Integer
Dim critString As String
Dim critData As Integer

    Select Case Index
    Case 0:    'Add
        ReDim Preserve Code(UBound(Code) + 1)
        ReDim Preserve Crit(UBound(Crit) + 1)
        If optCrit(0).Value = True Then
            Crit(UBound(Crit)) = 0
            If lstCrit.ListCount > 0 Then critString = "AND "
        Else
            Crit(UBound(Crit)) = 1
            If lstCrit.ListCount > 0 Then critString = "OR "
        End If
        
        'pgh 5.12.2005 mod827
        critString = critString & "(" & cmbSearch.Text & ") = "
        critData = 0
        
        If frarpt.Tag = "PL" And cmbSearch.Tag = "start_date" Then   'Pax List Date Check
            If Len(txtItem(1).Text) > 0 Then
                If IsDate(txtItem(1).Text) = False Then
                    MsgBox "Please Check the Dates", vbOKOnly, GetAppTitle
                    txtItem(0).SetFocus
                    Exit Sub
                ElseIf CDate(txtItem(0).Text) > CDate(txtItem(1).Text) Then
                    MsgBox "Please Check Date Range", vbOKOnly, GetAppTitle
                    txtItem(0).SetFocus
                    Exit Sub
                End If

            ElseIf IsDate(txtItem(0).Text) = False Then
                MsgBox "Please Check the Dates", vbOKOnly, GetAppTitle
                txtItem(0).SetFocus
                Exit Sub

            End If
        End If
        
        If cmb.enabled Then
            critString = critString & cmb.Text
            critData = cmb.ItemData(cmb.ListIndex)
        Else
            If Len(txtItem(1).Text) > 0 Then
                critString = critString & txtItem(0).Text & " - " & txtItem(1).Text
            Else
                critString = critString & txtItem(0).Text
            End If
            critData = -1
        End If
        
        lstCrit.AddItem critString
        lstCrit.ItemData(lstCrit.NewIndex) = critData
        
        Code(UBound(Code)) = cmbSearch.Tag
    Case 1:   'delete
        If lstCrit.ListCount <= 0 Then Exit Sub
        If lstCrit.ListCount = 1 Then
            Call lstCrit.clear
            ReDim Preserve Code(UBound(Code) - 1)
            ReDim Preserve Crit(UBound(Crit) - 1)
        Else
            j = lstCrit.ListIndex + 1
            lstCrit.RemoveItem (lstCrit.ListIndex)
            If j = 1 Then   'pgh - Remove AND or OR from next criteria
                lstCrit.List(0) = Right(lstCrit.List(0), Len(lstCrit.List(0)) - (4 - Crit(j + 1)))
            End If
            
            'pgh Bug Fix - Code & Crit indexes are 1 higher than
            'lstCrit index therefore don't need to - 1 from lstCrit.ListCount
            For i = j To lstCrit.ListCount
                Code(i) = Code(i + 1)
                Crit(i) = Crit(i + 1)
            Next i
            ReDim Preserve Code(UBound(Code) - 1)
            ReDim Preserve Crit(UBound(Crit) - 1)
        End If
    End Select
        
End Sub

Private Sub optsum_Click(Index As Integer)
    Select Case Index
        Case 0: 'detail
            optsum(0).Value = True
        Case 1: 'summary
            optsum(1).Value = True
    End Select
End Sub
