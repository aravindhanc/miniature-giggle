VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAirRpt 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Air Reports"
   ClientHeight    =   4500
   ClientLeft      =   75
   ClientTop       =   645
   ClientWidth     =   5130
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4500
   ScaleWidth      =   5130
   ShowInTaskbar   =   0   'False
   Begin MSComCtl2.DTPicker dtPick 
      Height          =   315
      Index           =   0
      Left            =   1320
      TabIndex        =   5
      Top             =   1200
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   556
      _Version        =   393216
      CustomFormat    =   "d MMM yyyy"
      Format          =   66191363
      CurrentDate     =   36937
   End
   Begin VB.Frame fraAir 
      Caption         =   "Airlines"
      Height          =   2415
      Left            =   120
      TabIndex        =   8
      Top             =   1560
      Width           =   4815
      Begin VB.CommandButton btnopt 
         Caption         =   "Remo&ve"
         Height          =   255
         Index           =   1
         Left            =   2520
         TabIndex        =   11
         Top             =   2040
         Width           =   975
      End
      Begin VB.CommandButton btnopt 
         Caption         =   "&Add"
         Height          =   255
         Index           =   0
         Left            =   1320
         TabIndex        =   10
         Top             =   2040
         Width           =   975
      End
      Begin VB.ListBox lstSup 
         Height          =   1620
         Left            =   120
         TabIndex        =   9
         Top             =   240
         Width           =   4575
      End
   End
   Begin VB.ComboBox cmbRep 
      Height          =   315
      Left            =   1320
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   240
      Width           =   3615
   End
   Begin VB.ComboBox cmbStatus 
      Height          =   315
      Left            =   1320
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   720
      Width           =   3615
   End
   Begin VB.CommandButton cmd 
      Caption         =   "&Help"
      Height          =   375
      Index           =   2
      Left            =   120
      TabIndex        =   14
      Top             =   4080
      Width           =   1215
   End
   Begin VB.CommandButton cmd 
      Caption         =   "&Close"
      Height          =   375
      Index           =   1
      Left            =   3720
      TabIndex        =   13
      Top             =   4080
      Width           =   1215
   End
   Begin VB.CommandButton cmd 
      Caption         =   "&Run Report"
      Height          =   375
      Index           =   0
      Left            =   2280
      TabIndex        =   12
      Top             =   4080
      Width           =   1215
   End
   Begin MSComCtl2.DTPicker dtPick 
      Height          =   315
      Index           =   1
      Left            =   3240
      TabIndex        =   7
      Top             =   1200
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   556
      _Version        =   393216
      CustomFormat    =   "d MMM yyyy"
      Format          =   66191363
      CurrentDate     =   36937
   End
   Begin VB.Label lbl 
      Caption         =   "Report &Type:"
      Height          =   255
      Index           =   4
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   975
   End
   Begin VB.Label lbl 
      Caption         =   "St&atus"
      Height          =   255
      Index           =   3
      Left            =   600
      TabIndex        =   2
      Top             =   720
      Width           =   615
   End
   Begin VB.Label lbl 
      Caption         =   "To:"
      Height          =   255
      Index           =   1
      Left            =   2760
      TabIndex        =   6
      Top             =   1200
      Width           =   255
   End
   Begin VB.Label lbl 
      Caption         =   "Date Range: "
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   4
      Top             =   1200
      Width           =   975
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Run Report"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Cancel"
         Index           =   1
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu optmnu 
         Caption         =   "&Add Supplier"
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Remove Supplier"
         Index           =   1
      End
   End
End
Attribute VB_Name = "frmAirRpt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Loading As Boolean

Private Sub btnopt_Click(Index As Integer)
    Call optmnu_Click(Index)
End Sub

Private Sub cmbRep_Click()

    If cmbRep.ListIndex = 0 Then
        frmAirRpt.Caption = "Ticket Report by Issue Date"
        btnOpt(0).enabled = True
        btnOpt(1).enabled = True
    ElseIf cmbRep.ListIndex = 1 Then
        frmAirRpt.Caption = "Ticket Report by Start Date"
        btnOpt(0).enabled = True
        btnOpt(1).enabled = True
    ElseIf cmbRep.ListIndex = 2 Then
        frmAirRpt.Caption = "Ticket Report by Airline"
        btnOpt(0).enabled = True
        btnOpt(1).enabled = True
    ElseIf cmbRep.ListIndex = 3 Then
        frmAirRpt.Caption = "IATA Sales Report"
        btnOpt(0).enabled = False
        btnOpt(1).enabled = False
        
    End If
    frmAirRpt.Tag = cmbRep.ListIndex
End Sub

Private Sub cmd_Click(Index As Integer)
Dim stDate As String
Dim endDate As String
Dim air_line As String
Dim head_aline As String
Dim frmTxt$
Dim frmGrpTxt$
Dim sort() As String
Dim rptName As String
Dim rptTitle As String
Dim param() As String
Dim subfrmTxt() As String
Dim i As Integer

    Select Case Index
        Case 0: 'run report
           
            Select Case Me.Tag
                     Case 0: 'Ticket Report by Issue Date
                            stDate = dtPick(0).Value
                            endDate = dtPick(1).Value
                            frmTxt$ = "{arc_view.issue_date} in Date(" & Year(stDate) & ", " & Month(stDate) & ", " & day(stDate) & ") to Date(" & Year(endDate) & ", " & Month(endDate) & ", " & day(endDate) & ")"
                    
'                            If cmbAirLine.Text <> [vALL] Then
'                                air_line = cmbAirLine.ItemData(cmbAirLine.ListIndex)
'                                frmTxt$ = frmTxt$ & " AND {arc_view.supplier_id} = " & air_line & ""
'                            End If
                             head_aline = ""
                             If lstSup.ListCount - 1 >= 0 Then
                                For i = 0 To lstSup.ListCount - 1
                                    air_line = lstSup.ItemData(i)
                                    head_aline = head_aline & lstSup.List(i) & "/"
                                    If i = 0 Then
                                        frmTxt$ = frmTxt$ & " AND {arc_view.supplier_id} = " & air_line & ""
                                    Else
                                        frmTxt$ = frmTxt$ & " OR {arc_view.supplier_id} = " & air_line & ""
                                    End If
                                Next i
                             End If
                            If head_aline <> "" Then
                                head_aline = mId(head_aline, 1, Len(head_aline) - 1)
                            End If
                            ReDim param(4)
                            param(1) = Format(dtPick(0).Value, gDateFmt)
                            param(2) = Format(dtPick(1).Value, gDateFmt)
                            param(3) = Trim$(cmbStatus.Text)
                            param(4) = head_aline
                            ReDim sort(2)
                            sort(1) = "arc_view.issue_date"
                            sort(2) = "arc_view.ticket_no"
                            ReDim subfrmTxt(0)
                            frmGrpTxt = ""
                            rptTitle = "Tickets by Issue Date"
                            rptName = gRPTDIR & "air_tick.rpt"

                     Case 1: 'Ticket Report by Start Date(Departure)
                            stDate = dtPick(0).Value
                            
                            endDate = dtPick(1).Value
                            
                            frmTxt$ = "{arc_view.start_date} in Date(" & Year(stDate) & ", " & Month(stDate) & ", " & day(stDate) & ") to Date(" & Year(endDate) & ", " & Month(endDate) & ", " & day(endDate) & ")"
                    
'                            If cmbAirLine.Text <> [vALL] Then
'                                air_line = cmbAirLine.ItemData(cmbAirLine.ListIndex)
'                                frmTxt$ = frmTxt$ & " AND {arc_view.supplier_id} = " & air_line & ""
'                            End If
                             head_aline = ""
                             If lstSup.ListCount - 1 >= 0 Then
                                For i = 0 To lstSup.ListCount - 1
                                    air_line = lstSup.ItemData(i)
                                    head_aline = head_aline & lstSup.List(i) & "/"
                                    If i = 0 Then
                                        frmTxt$ = frmTxt$ & " AND {arc_view.supplier_id} = " & air_line & ""
                                    Else
                                        frmTxt$ = frmTxt$ & " OR {arc_view.supplier_id} = " & air_line & ""
                                    End If
                                Next i
                             End If
                            If head_aline <> "" Then
                                head_aline = mId(head_aline, 1, Len(head_aline) - 1)
                            End If
                            ReDim param(4)
                            param(1) = Format(dtPick(0).Value, gDateFmt)
                            param(2) = Format(dtPick(1).Value, gDateFmt)
                            param(3) = Trim$(cmbStatus.Text)
                            param(4) = head_aline
                            ReDim sort(2)
                            sort(1) = "arc_view.start_date"
                            sort(2) = "arc_view.ticket_no"
                            ReDim subfrmTxt(0)
                            frmGrpTxt = ""
                            rptTitle = "Tickets by Start Date"
                            rptName = gRPTDIR & "air_tick.rpt"

                     Case 2: 'Ticket Report by Airline
                            stDate = dtPick(0).Value
                    
                            endDate = dtPick(1).Value
                            
                            frmTxt$ = "{arc_view.issue_date} in Date(" & Year(stDate) & ", " & Month(stDate) & ", " & day(stDate) & ") to Date(" & Year(endDate) & ", " & Month(endDate) & ", " & day(endDate) & ")"
                            
'                            If cmbAirLine.Text <> [vALL] Then
'                                air_line = cmbAirLine.ItemData(cmbAirLine.ListIndex)
'                                frmTxt$ = frmTxt$ & " AND {arc_view.supplier_id} = " & air_line & ""
'                            End If
                            head_aline = ""
                            If lstSup.ListCount - 1 >= 0 Then
                                For i = 0 To lstSup.ListCount - 1
                                    air_line = lstSup.ItemData(i)
                                    head_aline = head_aline & lstSup.List(i) & "/"
                                    If i = 0 Then
                                        frmTxt$ = frmTxt$ & " AND {arc_view.supplier_id} = " & air_line & ""
                                    Else
                                        frmTxt$ = frmTxt$ & " OR {arc_view.supplier_id} = " & air_line & ""
                                    End If
                                Next i
                             End If
                            If head_aline <> "" Then
                                head_aline = mId(head_aline, 1, Len(head_aline) - 1)
                            End If
                            ReDim param(4)
                            param(1) = Format(dtPick(0).Value, gDateFmt)
                            param(2) = Format(dtPick(1).Value, gDateFmt)
                            param(3) = Trim$(cmbStatus.Text)
                            param(4) = head_aline
                            ReDim sort(0)
                            ReDim subfrmTxt(0)
                            frmGrpTxt = ""
                            rptTitle = "Ticket Report by Airline"
                            rptName = gRPTDIR & "air_tick_supp.rpt"
                 
                     Case 3: 'ARC Report
                            If Len(dtPick(0).Tag) <= 0 Then
                                stDate = dtPick(0).Value
                                endDate = dtPick(1).Value
                            Else
                                dtPick(0).Value = dtPick(0).Tag
                                dtPick(1).Value = dtPick(1).Tag
                            End If
                            frmTxt$ = "{arc_view.issue_date} in Date(" & Year(stDate) & ", " & Month(stDate) & ", " & day(stDate) & ") to Date(" & Year(endDate) & ", " & Month(endDate) & ", " & day(endDate) & ")"
                    
                            ReDim param(2)
                            param(1) = Format(dtPick(0).Value, gDateFmt)
                            param(2) = Format(dtPick(1).Value, gDateFmt)
                            ReDim sort(0)
                            ReDim subfrmTxt(0)
                            frmGrpTxt = ""
                            rptTitle = "IATA Sales Report"
                            rptName = gRPTDIR & "air_sales.rpt"
                    Case 4: 'by weekly Sale report
            End Select
            Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
        Case 1: 'close
            Unload Me
        Case 2: 'help
    End Select

End Sub
Private Sub flemnu_Click(Index As Integer)
    Call cmd_Click(Index)
End Sub

Private Sub Form_Load()
Dim txtSQL$

    gCHANGE = False
    Loading = True
    
    frmAirDetail.Caption = "Air Ticket Reports"
    
    cmbRep.AddItem "Ticket Report by Issue Date"
    cmbRep.AddItem "Ticket Report by Start Date"
    cmbRep.AddItem "Ticket Report by Airline"
    cmbRep.AddItem "IATA Sales Report"
    'cmbRep.AddItem "ByWeekly Sale Report"
    cmbRep.ListIndex = 0
    
    cmbStatus.AddItem vALL, 0
    cmbStatus.AddItem "Cancelled", 1
    cmbStatus.AddItem "Cash Refund", 2
    cmbStatus.AddItem "Voided", 3
    cmbStatus.ListIndex = 0
    
    dtPick(0).CustomFormat = gDateFmt
    dtPick(0).Value = Now
    dtPick(1).CustomFormat = gDateFmt
    dtPick(1).Value = Now + 7
        
    If Len(frmAir.btnAdm(0).Tag) > 0 And Len(frmAir.btnAdm(2).Tag) > 0 Then
        dtPick(0).Value = frmAir.btnAdm(0).Tag
        dtPick(1).Value = frmAir.btnAdm(2).Tag
        cmbRep.ListIndex = 3
    End If
    
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        frmAir.btnAdm(0).Tag = dtPick(0).Value
        frmAir.btnAdm(2).Tag = dtPick(1).Value
End Sub

Private Sub optmnu_Click(Index As Integer)
Dim txtSQL$, searchStr$

    Select Case Index
    Case 0:     'Add report item
        
        LoadVBForm frmFindRef
        gCHANGE = False
        frmFindRef.optRef(0).enabled = False
        frmFindRef.optRef(1).Value = True
        frmFindRef.Show vbModal
        If gCHANGE = True Then
            lstSup.AddItem Trim$(frmFindRef.txtItem(0).Text)
            lstSup.ItemData(lstSup.NewIndex) = Val(frmFindRef.Tag)
            lstSup.Tag = Val(frmFindRef.Tag)
        End If
    
    Case 1:     'Remove report item
        If lstSup.ListIndex < 0 Then Exit Sub
        If lstSup.ListCount = 1 Then
            lstSup.clear
        Else
            lstSup.RemoveItem (lstSup.ListIndex)
            lstSup.ListIndex = 0
        End If
    
    End Select
End Sub
