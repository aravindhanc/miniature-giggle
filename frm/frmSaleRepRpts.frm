VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmSaleRepRpts 
   Caption         =   "Sale Representative Reports"
   ClientHeight    =   6450
   ClientLeft      =   75
   ClientTop       =   360
   ClientWidth     =   6810
   LinkTopic       =   "Form1"
   ScaleHeight     =   6450
   ScaleWidth      =   6810
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   375
      Left            =   4800
      TabIndex        =   31
      Top             =   3480
      Width           =   1815
   End
   Begin VB.CommandButton cmdCheck 
      Caption         =   "Check All"
      Height          =   315
      Index           =   1
      Left            =   2520
      TabIndex        =   18
      Top             =   5040
      Width           =   1815
   End
   Begin VB.ListBox lstStatus 
      Height          =   1410
      ItemData        =   "frmSaleRepRpts.frx":0000
      Left            =   2400
      List            =   "frmSaleRepRpts.frx":0002
      Style           =   1  'Checkbox
      TabIndex        =   17
      Top             =   3600
      Width           =   2175
   End
   Begin VB.Frame fme 
      Caption         =   "Select breakdown of report :"
      Height          =   1095
      Index           =   2
      Left            =   3960
      TabIndex        =   29
      Top             =   1680
      Width           =   2775
      Begin VB.OptionButton optType 
         Caption         =   "By Territory && Area && Customer"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   14
         Top             =   720
         Width           =   2535
      End
      Begin VB.OptionButton optType 
         Caption         =   "By Territory && Area"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   13
         Top             =   480
         Width           =   2055
      End
      Begin VB.OptionButton optType 
         Caption         =   "By Territory"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   12
         Top             =   240
         Value           =   -1  'True
         Width           =   1335
      End
   End
   Begin VB.Frame fme 
      Caption         =   "Select type of sales :"
      Height          =   1575
      Index           =   1
      Left            =   120
      TabIndex        =   28
      Top             =   1680
      Width           =   3735
      Begin VB.OptionButton optSales 
         Caption         =   "Total Destination Tour Classification Sales"
         Height          =   255
         Index           =   4
         Left            =   120
         TabIndex        =   11
         Top             =   1200
         Width           =   3375
      End
      Begin VB.OptionButton optSales 
         Caption         =   "Total Destination Tour Market Sales"
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   10
         Top             =   960
         Width           =   2895
      End
      Begin VB.OptionButton optSales 
         Caption         =   "Total Product Type Sales"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   9
         Top             =   720
         Width           =   2655
      End
      Begin VB.OptionButton optSales 
         Caption         =   "Total Brand Sales"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   8
         Top             =   480
         Width           =   2655
      End
      Begin VB.OptionButton optSales 
         Caption         =   "Total Sales"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   7
         Top             =   240
         Value           =   -1  'True
         Width           =   2655
      End
   End
   Begin VB.Frame fme 
      Caption         =   "Select a Date :"
      Height          =   1455
      Index           =   0
      Left            =   120
      TabIndex        =   25
      Top             =   120
      Width           =   5055
      Begin VB.OptionButton optDate 
         Caption         =   "By Year"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   5
         Top             =   1110
         Width           =   1215
      End
      Begin VB.OptionButton optDate 
         Caption         =   "By Month"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   3
         Top             =   750
         Width           =   1215
      End
      Begin VB.OptionButton optDate 
         Caption         =   "Date Range"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   0
         Top             =   390
         Value           =   -1  'True
         Width           =   1335
      End
      Begin MSComCtl2.DTPicker dtRange 
         Height          =   315
         Index           =   0
         Left            =   1920
         TabIndex        =   1
         Top             =   360
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         Format          =   65929217
         CurrentDate     =   36892
      End
      Begin MSComCtl2.DTPicker dtRange 
         Height          =   315
         Index           =   1
         Left            =   3480
         TabIndex        =   2
         Top             =   360
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         Format          =   65929217
         CurrentDate     =   36892
      End
      Begin MSComCtl2.DTPicker dtMonth 
         Height          =   315
         Left            =   1920
         TabIndex        =   4
         Top             =   720
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "MMMM"
         Format          =   65929219
         CurrentDate     =   36892
      End
      Begin MSComCtl2.DTPicker dtYear 
         Height          =   315
         Left            =   1920
         TabIndex        =   6
         Top             =   1080
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "yyy"
         Format          =   65929219
         CurrentDate     =   36892
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Bookings From:"
         Height          =   255
         Index           =   0
         Left            =   1920
         TabIndex        =   27
         Top             =   120
         Width           =   1215
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Bookings To:"
         Height          =   255
         Index           =   3
         Left            =   3480
         TabIndex        =   26
         Top             =   120
         Width           =   1215
      End
   End
   Begin VB.CommandButton cmdCheck 
      Caption         =   "Check All"
      Height          =   315
      Index           =   0
      Left            =   240
      TabIndex        =   16
      Top             =   6000
      Width           =   1815
   End
   Begin VB.ComboBox cmbCurr 
      Height          =   315
      Left            =   5280
      TabIndex        =   23
      Text            =   "Combo1"
      Top             =   360
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.CommandButton cmd 
      Caption         =   "&Preview Report"
      Height          =   495
      Index           =   0
      Left            =   5160
      TabIndex        =   19
      Top             =   4440
      Width           =   1335
   End
   Begin VB.CommandButton cmd 
      Caption         =   "&Cancel"
      Height          =   495
      Index           =   2
      Left            =   5160
      TabIndex        =   21
      Top             =   5880
      Width           =   1335
   End
   Begin VB.CommandButton cmd 
      Caption         =   "&Run Report"
      Height          =   495
      Index           =   1
      Left            =   5160
      TabIndex        =   20
      Top             =   5160
      Width           =   1335
   End
   Begin VB.ListBox lstSalesReps 
      Height          =   2310
      ItemData        =   "frmSaleRepRpts.frx":0004
      Left            =   120
      List            =   "frmSaleRepRpts.frx":0006
      Style           =   1  'Checkbox
      TabIndex        =   15
      Top             =   3600
      Width           =   2175
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&Status Of Bookings:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   2520
      TabIndex        =   30
      Top             =   3360
      Width           =   1695
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Currency:"
      Height          =   255
      Index           =   6
      Left            =   5400
      TabIndex        =   24
      Top             =   120
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&Sale Representatives:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   22
      Top             =   3360
      Width           =   1695
   End
End
Attribute VB_Name = "frmSaleRepRpts"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim sales() As String


Private Sub cmd_Click(Index As Integer)
'******NOTE*****
'This procedure will need to be modified for
'Crystal 8.5. Report contains subreport not
'currently handled by the viewreport function

Dim frmTxt$
Dim frmtxt2$
Dim txtSQL$
Dim rcds&
Dim i As Integer
Dim j As Integer
Dim brands$, ProductTypes$, tourMarkets$
Dim tourClassifications$, status$
Dim fromDate As String, toDate As String
Dim monthDate As String
Dim YearDate As String
Dim tmpStatus As String
Dim rpt1 As Object

    frmTxt$ = ""
    frmtxt2$ = ""
    
    'Ensure that selections are made
    If Index = 0 Or Index = 1 Then
        If lstSalesReps.selCount < 1 Then
            Call MsgBox("At least ONE sales representative must be selected.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        If lstStatus.selCount < 1 Then
            Call MsgBox("At least ONE status must be selected.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
    End If
    
    'include dates in selection formula for sub-report
    If optDate(0).Value = True Then
        fromDate = "Date(" & Year(dtRange(0).Value) & ", " & Month(dtRange(0).Value) & ", " & day(dtRange(0).Value) & ")"
        toDate = "Date(" & Year(dtRange(1).Value) & ", " & Month(dtRange(1).Value) & ", " & day(dtRange(1).Value) & ")"
        frmTxt$ = "{fit_trip_supplier_view2.date_entered} in " & fromDate & " to " & toDate & ""
    ElseIf optDate(1).Value = True Then
        monthDate = Month(dtMonth.Value)
        frmTxt$ = "Month({fit_trip_supplier_view2.date_entered}) = " & monthDate & ""
    Else
        YearDate = Year(dtYear.Value)
        frmTxt$ = "Year({fit_trip_supplier_view2.date_entered}) = " & YearDate & ""
    End If
        
    'include booking status's selected in selection formula for sub-report
    status$ = ""
    For i = 0 To lstStatus.ListCount - 1
        If lstStatus.Selected(i) = True Then
            Select Case i
            Case 0: 'On Request
                tmpStatus = "'R'"
            Case 1:     'Quoted
                tmpStatus = "'Q'"
            Case 2:     'Operation
                tmpStatus = "'O'"
            Case 3:     'Cancelled
                tmpStatus = "'X'"
            End Select
            If Len(status$) = 0 Then
                status$ = tmpStatus
            Else
                status$ = status$ & ", " & tmpStatus
            End If
        End If
    Next i
    frmTxt$ = frmTxt$ & " AND {fit_trip_supplier_view2.status1} IN [" & status$ & "]"
                
    Select Case Index
    Case 0:     'preview
        
        For i = 0 To lstSalesReps.ListCount - 1
            If lstSalesReps.Selected(i) = True Then
                ''ADD in check for type of report to display
                ''SHOW DEFAULT REPORT FOR NOW
                
                'include brand criteria for this sales rep
                txtSQL$ = "SELECT brand_id FROM user_brands WHERE usr_id = '" & sales(i) & "'"
                rcds& = ATTEMPT(0, QUERY, txtSQL, False)
                If rcds& >= 1 Then
                    brands$ = ""
                    Do Until RECSET(0).EOF
                        If Len(brands$) = 0 Then
                            brands$ = RECSET(0)("brand_id")
                        Else
                            brands$ = brands$ & ", " & RECSET(0)("brand_id")
                        End If
                        RECSET(0).MoveNext
                    Loop
                    frmTxt$ = frmTxt$ & " AND {fit_trip_supplier_view2.brand_id} IN [" & brands$ & "]"
                End If
                
                'include product types criteria for this sales rep
                txtSQL$ = "SELECT pckg_type FROM user_product_types WHERE usr_id = '" & sales(i) & "'"
                rcds& = ATTEMPT(0, QUERY, txtSQL, False)
                If rcds& >= 1 Then
                    ProductTypes$ = ""
                    Do Until RECSET(0).EOF
                        If Len(ProductTypes$) = 0 Then
                            ProductTypes$ = RECSET(0)("pckg_type")
                        Else
                            ProductTypes$ = ProductTypes$ & ", " & RECSET(0)("pckg_type")
                        End If
                        RECSET(0).MoveNext
                    Loop
                    frmTxt$ = frmTxt$ & " AND {fit_trip_supplier_view2.pckg_type} IN [" & ProductTypes$ & "]"
                End If
                
                'include tour market criteria for this sales rep
                txtSQL$ = "SELECT tour_market_id FROM user_tour_markets WHERE usr_id = '" & sales(i) & "'"
                rcds& = ATTEMPT(0, QUERY, txtSQL, False)
                If rcds& >= 1 Then
                    tourMarkets$ = ""
                    Do Until RECSET(0).EOF
                        If Len(tourMarkets$) = 0 Then
                            tourMarkets$ = RECSET(0)("tour_market_id")
                        Else
                            tourMarkets$ = tourMarkets$ & ", " & RECSET(0)("tour_market_id")
                        End If
                        RECSET(0).MoveNext
                    Loop
                    frmTxt$ = frmTxt$ & " AND {fit_trip_supplier_view2.tour_market_id} IN [" & tourMarkets$ & "]"
                End If
                
                'include tour classification criteria for this sales rep
                txtSQL$ = "SELECT tour_classification_id FROM user_tour_classifications WHERE usr_id = '" & sales(i) & "'"
                rcds& = ATTEMPT(0, QUERY, txtSQL, False)
                If rcds& >= 1 Then
                    tourClassifications$ = ""
                    Do Until RECSET(0).EOF
                        If Len(tourClassifications$) = 0 Then
                            tourClassifications$ = RECSET(0)("tour_classification_id")
                        Else
                            tourClassifications$ = tourClassifications$ & ", " & RECSET(0)("tour_classification_id")
                        End If
                        RECSET(0).MoveNext
                    Loop
                    frmTxt$ = frmTxt$ & " AND {fit_trip_supplier_view2.tour_classification_id} IN [" & tourClassifications$ & "]"
                End If
                
                rpt1.ReportFileName = gRPTDIR & "sr_test1.rpt"
                rpt1.WindowTitle = "Sales Reps/Territories/Areas/Customer Totals"
                rpt1.ReportTitle = "Sales Reps/Territories/Areas/Customer Totals"

                'Change group selection criteria in main report
                frmtxt2$ = "{salesrep_terr_area_cust_view.company_code} = " & gCoID & " AND {salesrep_terr_area_cust_view.usr_id} = '" & sales(i) & "'"
                rpt1.GroupSelectionFormula = frmtxt2$

                'Change selection criteria for sub-report
                rpt1.SubreportToChange = "brand_sales"
                rpt1.SelectionFormula = frmTxt$
                rpt1.SubreportToChange = ""
        
                On Error GoTo CrystalErr
                rpt1.Action = 0
                
            End If
        
        Next i
        
    Case 1:  'print
               
        'Print report for each sales rep. selected
        For i = 0 To lstSalesReps.ListCount - 1
            If lstSalesReps.Selected(i) = True Then
                ''ADD in check for type of report to display
                ''SHOW DEFAULT REPORT FOR NOW
                
                'include brand criteria for this sales rep
                txtSQL$ = "SELECT brand_id FROM user_brands WHERE usr_id = '" & sales(i) & "'"
                rcds& = ATTEMPT(0, QUERY, txtSQL, False)
                If rcds& >= 1 Then
                    brands$ = ""
                    Do Until RECSET(0).EOF
                        If Len(brands$) = 0 Then
                            brands$ = RECSET(0)("brand_id")
                        Else
                            brands$ = brands$ & ", " & RECSET(0)("brand_id")
                        End If
                        RECSET(0).MoveNext
                    Loop
                    frmTxt$ = "{fit_trip_supplier_view2.brand_id} IN [" & brands$ & "]"
                End If
                
                'include product types criteria for this sales rep
                txtSQL$ = "SELECT pckg_type FROM user_product_types WHERE usr_id = '" & sales(i) & "'"
                rcds& = ATTEMPT(0, QUERY, txtSQL, False)
                If rcds& >= 1 Then
                    ProductTypes$ = ""
                    Do Until RECSET(0).EOF
                        If Len(ProductTypes$) = 0 Then
                            ProductTypes$ = RECSET(0)("pckg_type")
                        Else
                            ProductTypes$ = ProductTypes$ & ", " & RECSET(0)("pckg_type")
                        End If
                        RECSET(0).MoveNext
                    Loop
                    frmTxt$ = frmTxt$ & " AND {fit_trip_supplier_view2.pckg_type} IN [" & ProductTypes$ & "]"
                End If
                
                'include tour market criteria for this sales rep
                txtSQL$ = "SELECT tour_market_id FROM user_tour_markets WHERE usr_id = '" & sales(i) & "'"
                rcds& = ATTEMPT(0, QUERY, txtSQL, False)
                If rcds& >= 1 Then
                    tourMarkets$ = ""
                    Do Until RECSET(0).EOF
                        If Len(tourMarkets$) = 0 Then
                            tourMarkets$ = RECSET(0)("tour_market_id")
                        Else
                            tourMarkets$ = tourMarkets$ & ", " & RECSET(0)("tour_market_id")
                        End If
                        RECSET(0).MoveNext
                    Loop
                    frmTxt$ = frmTxt$ & " AND {fit_trip_supplier_view2.tour_market_id} IN [" & tourMarkets$ & "]"
                End If
                
                'include tour classification criteria for this sales rep
                txtSQL$ = "SELECT tour_classification_id FROM user_tour_classifications WHERE usr_id = '" & sales(i) & "'"
                rcds& = ATTEMPT(0, QUERY, txtSQL, False)
                If rcds& >= 1 Then
                    tourClassifications$ = ""
                    Do Until RECSET(0).EOF
                        If Len(tourClassifications$) = 0 Then
                            tourClassifications$ = RECSET(0)("tour_classification_id")
                        Else
                            tourClassifications$ = tourClassifications$ & ", " & RECSET(0)("tour_classification_id")
                        End If
                        RECSET(0).MoveNext
                    Loop
                    frmTxt$ = frmTxt$ & " AND {fit_trip_supplier_view2.tour_classification_id} IN [" & tourClassifications$ & "]"
                End If
                
                rpt1.ReportFileName = gRPTDIR & "sr_test2.rpt"
                rpt1.WindowTitle = "Sales Reps/Territories/Areas/Customer Totals"
                rpt1.ReportTitle = "Sales Reps/Territories/Areas/Customer Totals"

                'Change selection criteria for sub-report
                rpt1.SubreportToChange = "brand_sales"
                rpt1.SelectionFormula = frmTxt$
                rpt1.SubreportToChange = ""

                'Change group selection criteria in main report
                frmtxt2$ = "{salesrep_terr_area_cust_view.company_code} = " & gCoID & " AND {salesrep_terr_area_cust_view.usr_id} = '" & sales(i) & "'"
                rpt1.GroupSelectionFormula = frmtxt2$
        
                On Error GoTo CrystalErr
                rpt1.Action = 0
                                
            End If
        
        Next i
         
    Case 2:     'Cancel
        Unload Me
    
    End Select
    
CrystalErr:

End Sub

Private Sub cmdCheck_Click(Index As Integer)
Dim i As Integer
    If cmdCheck(Index).Caption = "Check All" Then
        cmdCheck(Index).Caption = "Uncheck All"
        If Index = 0 Then   'Sales Reps
            For i = 0 To lstSalesReps.ListCount - 1
                lstSalesReps.Selected(i) = True
            Next i
        ElseIf Index = 1 Then   'Status
            For i = 0 To lstStatus.ListCount - 1
                lstStatus.Selected(i) = True
            Next i
        End If
    Else
        cmdCheck(Index).Caption = "Check All"
        If Index = 0 Then   'Sales Reps
            For i = 0 To lstSalesReps.ListCount - 1
                lstSalesReps.Selected(i) = False
            Next i
        ElseIf Index = 1 Then   'Status
            For i = 0 To lstStatus.ListCount - 1
                lstStatus.Selected(i) = False
            Next i
        End If
    End If
End Sub

Private Sub Command1_Click()

    frmSalesRpt.Show vbModal

End Sub

Private Sub Form_Load()
Dim i As Integer
Dim txtSQL$
    
    'set default dates for date pickers
    For i = 0 To 1
        dtRange(i).Format = dtpCustom
        dtRange(i).CustomFormat = gDateFmt
        dtRange(i).Value = Now
    Next i
        
    'load sale reps
    ReDim sales(0)
    txtSQL$ = "SELECT usr_name, usr_id FROM users WHERE company_code = " & gCoID & " AND usr_group = 9 ORDER BY usr_name"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        i = 0
        Do Until RECSET(0).EOF
            lstSalesReps.AddItem RECSET(0)("usr_name")
            ReDim Preserve sales(i)
            sales(i) = RECSET(0)("usr_id")
            lstSalesReps.ItemData(lstSalesReps.NewIndex) = i
            i = i + 1
            RECSET(0).MoveNext
        Loop
        lstSalesReps.ListIndex = 1
    End If
       
    'load booking status
    lstStatus.clear
    lstStatus.AddItem "On Request", 0
    lstStatus.AddItem "Quotation", 1
    lstStatus.AddItem "Operation", 2
    lstStatus.AddItem "Cancelled", 3
              
    'load currencies
    txtSQL$ = "SELECT DISTINCT 0, currency_code + ' - ' + description FROM curr WHERE currency_type = 2 ORDER BY currency_code + ' - ' + description"     '2 = Product Currency
    Call LoadBox(cmbCurr, txtSQL$, 0)
    Call optDate_Click(0)
    
End Sub

Private Sub optDate_Click(Index As Integer)
    Select Case Index
    Case 0
        dtRange(0).enabled = True
        dtRange(1).enabled = True
        dtMonth.enabled = False
        dtYear.enabled = False
    Case 1
        dtRange(0).enabled = False
        dtRange(1).enabled = False
        dtMonth.enabled = True
        dtYear.enabled = False
    Case 2
        dtRange(0).enabled = False
        dtRange(1).enabled = False
        dtMonth.enabled = False
        dtYear.enabled = True
    End Select
End Sub
