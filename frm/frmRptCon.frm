VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmRptCon 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Activity Report"
   ClientHeight    =   8670
   ClientLeft      =   2010
   ClientTop       =   855
   ClientWidth     =   9360
   Icon            =   "frmRptCon.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8670
   ScaleWidth      =   9360
   ShowInTaskbar   =   0   'False
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   495
      Left            =   0
      ScaleHeight     =   495
      ScaleWidth      =   9360
      TabIndex        =   31
      Top             =   8175
      Width           =   9360
      Begin VB.CommandButton btnsel 
         Caption         =   "&View"
         Height          =   375
         Index           =   0
         Left            =   600
         TabIndex        =   25
         Top             =   0
         Width           =   1095
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "&Cancel"
         Height          =   375
         Index           =   4
         Left            =   5160
         TabIndex        =   27
         Top             =   0
         Width           =   1095
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "&Send"
         Height          =   375
         Index           =   2
         Left            =   2880
         TabIndex        =   26
         Top             =   0
         Visible         =   0   'False
         Width           =   1095
      End
   End
   Begin VB.ComboBox cmbMrkt 
      Height          =   315
      Left            =   1200
      Style           =   2  'Dropdown List
      TabIndex        =   16
      Top             =   2760
      Width           =   4095
   End
   Begin VB.Frame Frame2 
      Caption         =   "Date Ran&ge:"
      Height          =   1935
      Left            =   4320
      TabIndex        =   7
      Top             =   120
      Width           =   2175
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   285
         Index           =   0
         Left            =   600
         TabIndex        =   9
         Top             =   480
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "dd MMM yy"
         Format          =   64159747
         CurrentDate     =   36880
      End
      Begin VB.CheckBox chkOver 
         Caption         =   "Show Services for Overlapping Dates"
         Height          =   375
         Left            =   120
         TabIndex        =   12
         Top             =   1320
         Width           =   1935
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   285
         Index           =   1
         Left            =   600
         TabIndex        =   11
         Top             =   840
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "dd MMM yy"
         Format          =   64159747
         CurrentDate     =   36880
      End
      Begin VB.Label lbl 
         Alignment       =   2  'Center
         Caption         =   "&To:"
         Height          =   255
         Index           =   4
         Left            =   120
         TabIndex        =   10
         Top             =   840
         Width           =   375
      End
      Begin VB.Label lbl 
         Alignment       =   2  'Center
         Caption         =   "From:"
         Height          =   255
         Index           =   6
         Left            =   120
         TabIndex        =   8
         Top             =   480
         Width           =   375
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Su&ppliers:"
      Height          =   1815
      Left            =   120
      TabIndex        =   21
      Top             =   5880
      Width           =   8415
      Begin VB.CommandButton btnopt 
         Caption         =   "Remo&ve"
         Height          =   255
         Index           =   4
         Left            =   7320
         TabIndex        =   24
         Top             =   720
         Width           =   975
      End
      Begin VB.CommandButton btnopt 
         Caption         =   "A&dd"
         Height          =   255
         Index           =   3
         Left            =   7320
         TabIndex        =   23
         Top             =   360
         Width           =   975
      End
      Begin VB.ListBox lstSup 
         Height          =   1410
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   22
         Top             =   240
         Width           =   7095
      End
   End
   Begin VB.ComboBox cmbType 
      Height          =   315
      Left            =   1200
      Style           =   2  'Dropdown List
      TabIndex        =   14
      Top             =   2400
      Width           =   4095
   End
   Begin VB.Frame fra 
      Height          =   2655
      Left            =   120
      TabIndex        =   17
      Top             =   3120
      Width           =   8415
      Begin VB.ListBox lstCon 
         Height          =   2205
         ItemData        =   "frmRptCon.frx":000C
         Left            =   120
         List            =   "frmRptCon.frx":000E
         TabIndex        =   18
         Top             =   240
         Width           =   7095
      End
      Begin VB.CommandButton btnopt 
         Caption         =   "&Add"
         Height          =   255
         Index           =   0
         Left            =   7320
         TabIndex        =   19
         Top             =   360
         Width           =   975
      End
      Begin VB.CommandButton btnopt 
         Caption         =   "Re&move"
         Height          =   255
         Index           =   1
         Left            =   7320
         TabIndex        =   20
         Top             =   720
         Width           =   975
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Reservation &Status"
      Height          =   1335
      Left            =   120
      TabIndex        =   2
      Top             =   720
      Width           =   2895
      Begin VB.CheckBox chkStatus 
         Caption         =   "Cancelled Option"
         Height          =   495
         Index           =   5
         Left            =   1680
         TabIndex        =   34
         Tag             =   "'XU'"
         Top             =   720
         Width           =   1095
      End
      Begin VB.CheckBox chkStatus 
         Caption         =   "Option"
         Height          =   255
         Index           =   4
         Left            =   240
         TabIndex        =   33
         Tag             =   "'U'"
         Top             =   840
         Value           =   1  'Checked
         Width           =   975
      End
      Begin VB.CheckBox chkStatus 
         Caption         =   "Confirmed"
         Height          =   195
         Index           =   3
         Left            =   1680
         TabIndex        =   5
         Tag             =   "'Q'"
         Top             =   240
         Value           =   1  'Checked
         Width           =   1095
      End
      Begin VB.CheckBox chkStatus 
         Caption         =   "Operation"
         Height          =   195
         Index           =   2
         Left            =   240
         TabIndex        =   4
         Tag             =   "'O'"
         Top             =   480
         Value           =   1  'Checked
         Width           =   1095
      End
      Begin VB.CheckBox chkStatus 
         Caption         =   "On Request"
         Height          =   195
         Index           =   1
         Left            =   240
         TabIndex        =   3
         Tag             =   "'R'"
         Top             =   240
         Value           =   1  'Checked
         Width           =   1215
      End
      Begin VB.CheckBox chkStatus 
         Caption         =   "Cancelled"
         Height          =   195
         Index           =   0
         Left            =   1680
         TabIndex        =   6
         Tag             =   "'X'"
         Top             =   480
         Value           =   1  'Checked
         Width           =   1095
      End
   End
   Begin VB.ComboBox cmbRpt 
      Height          =   315
      Left            =   120
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   360
      Width           =   3855
   End
   Begin MSComDlg.CommonDialog CMD1 
      Left            =   8280
      Top             =   1560
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label lbl 
      Caption         =   "&Contracts:"
      Height          =   255
      Index           =   1
      Left            =   8400
      TabIndex        =   32
      Top             =   7440
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "&Market Code:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   8
      Left            =   120
      TabIndex        =   15
      Top             =   2760
      Width           =   975
   End
   Begin VB.Label lbl 
      Caption         =   "Service &Type:"
      Height          =   255
      Index           =   7
      Left            =   120
      TabIndex        =   13
      Top             =   2400
      Width           =   1095
   End
   Begin VB.Label lbl 
      Caption         =   "Multiple Package Reports must be done in the Tour Series."
      ForeColor       =   &H000000FF&
      Height          =   255
      Index           =   5
      Left            =   240
      TabIndex        =   30
      Top             =   7800
      Width           =   4335
   End
   Begin VB.Label lbl 
      Caption         =   "Report &Type:"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   975
   End
   Begin VB.Label lbl 
      Caption         =   "&Date Range:"
      Height          =   255
      Index           =   3
      Left            =   4440
      TabIndex        =   28
      Top             =   120
      Width           =   975
   End
   Begin VB.Label lbl 
      Caption         =   "&Contracts:"
      Height          =   255
      Index           =   2
      Left            =   8400
      TabIndex        =   29
      Top             =   7800
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&View"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Send"
         Index           =   2
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Cancel"
         Index           =   4
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu optmnu 
         Caption         =   "&Add Contract ..."
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Remove Contract"
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu optmnu 
         Caption         =   "Add Supplier"
         Index           =   3
      End
      Begin VB.Menu optmnu 
         Caption         =   "Remove Supplier"
         Index           =   4
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   5
      End
      Begin VB.Menu optmnu 
         Caption         =   "E&xport Insurance List"
         Index           =   6
      End
   End
End
Attribute VB_Name = "frmRptCon"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Boolean

Private Sub ExportInsurance()
Dim i As Integer
Dim j As Integer
Dim txtSQL$, inTxt$, stat$, supp$, contract$

    CMD1.DialogTitle = "Save As"
    CMD1.InitDir = "C:\"
    CMD1.Filter = "Text Files (*.txt)|*.txt"
    CMD1.ShowSave
    
    If Len(CMD1.Filename) <= 0 Then Exit Sub
    
    If Right$(CMD1.Filename, 4) <> ".txt" Then
        CMD1.Filename = CMD1.Filename & ".txt"
    End If
    
    supp$ = ""
    For j = 0 To lstSup.ListCount - 1
        If j = 0 Then
            supp$ = supp$ & lstSup.ItemData(j)
        Else
            supp$ = supp$ & ", " & lstSup.ItemData(j)
        End If
    Next j
    
    txtSQL$ = "SELECT first_name, last_name, fit_trip_detail_supplier.trip_id, option_date, start_date FROM fit_trip_detail_supplier"
    txtSQL$ = txtSQL$ & " INNER JOIN trip_rooms ON (fit_trip_detail_supplier.trip_id = trip_rooms.trip_id AND fit_trip_detail_supplier.detail_date = trip_rooms.room_date AND fit_trip_detail_supplier.room_id = trip_rooms.room_id)"
    txtSQL$ = txtSQL$ & " INNER JOIN pax_list ON (trip_rooms.trip_id = pax_list.trip_id AND trip_rooms.pax_id = pax_list.pax_id)"
    txtSQL$ = txtSQL$ & " INNER JOIN trip_header ON (fit_trip_detail_supplier.trip_id = trip_header.trip_id)"
    txtSQL$ = txtSQL$ & " WHERE trip_header.option_date >= '" & Format(DTPick(0).Value, gDateFmt) & "' AND trip_header.option_date <= '" & Format(DTPick(1).Value, gDateFmt) & "'"
    txtSQL$ = txtSQL$ & " AND contract_id IN ("
    
    contract$ = ""
    For j = 0 To lstCon.ListCount - 1
        If j = 0 Then
            contract$ = contract$ & lstCon.ItemData(j)
        Else
            contract$ = contract$ & ", " & lstCon.ItemData(j)
        End If
    Next j
    txtSQL$ = txtSQL$ & contract$ & ")"
    If cmbMrkt.ListIndex > 0 Then
        txtSQL$ = txtSQL$ & " AND trip_header.market_code = " & cmbMrkt.ItemData(cmbMrkt.ListIndex)
    End If
    txtSQL$ = txtSQL$ & " AND status1 IN ("
    stat$ = ""
    For j = 0 To 5
        If chkStatus(j).Value = vbChecked Then
            If Len(stat$) <= 0 Then
                stat$ = stat$ & chkStatus(j).Tag
            Else
                stat$ = stat$ & ", " & chkStatus(j).Tag
            End If
        End If
    Next j
    txtSQL$ = txtSQL$ & stat$ & ")"
    txtSQL$ = txtSQL$ & " AND fit_trip_detail_supplier.trip_id NOT IN (SELECT DISTINCT trip_id FROM transaction_insurance_view WHERE supplier IN (" & supp$ & "))"
    txtSQL$ = txtSQL$ & " ORDER BY option_date, fit_trip_detail_supplier.trip_id"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        i = FreeFile
        Open CMD1.Filename For Output As #i
        Do Until RECSET(0).EOF
            inTxt$ = ""
            inTxt$ = inTxt$ & Space(8)
            inTxt$ = inTxt$ & Space(16)
            inTxt$ = inTxt$ & Left$(RECSET(0)("first_name"), 20) & Space(20 - Len(Trim$(Left$(RECSET(0)("first_name"), 20))))
            inTxt$ = inTxt$ & Left$(RECSET(0)("last_name"), 20) & Space(20 - Len(Trim$(Left$(RECSET(0)("last_name"), 20))))
            inTxt$ = inTxt$ & Space(1)
            inTxt$ = inTxt$ & Space(10)
            inTxt$ = inTxt$ & Space(3)
            inTxt$ = inTxt$ & Space(9)
            inTxt$ = inTxt$ & Space(30)
            inTxt$ = inTxt$ & Space(20)
            inTxt$ = inTxt$ & Space(2)
            inTxt$ = inTxt$ & Space(10)
            inTxt$ = inTxt$ & Space(10)
            inTxt$ = inTxt$ & Space(15)
            inTxt$ = inTxt$ & Space(10)
            inTxt$ = inTxt$ & Space(20)
            inTxt$ = inTxt$ & Space(20)
            inTxt$ = inTxt$ & Space(20)
            inTxt$ = inTxt$ & Space(1)
            inTxt$ = inTxt$ & Space(10)
            inTxt$ = inTxt$ & Space(9)
            inTxt$ = inTxt$ & Format(RECSET(0)("option_date"), "MM/DD/YYYY")
            inTxt$ = inTxt$ & Format(RECSET(0)("start_date"), "MM/DD/YYYY")
            inTxt$ = inTxt$ & Space(10)
            inTxt$ = inTxt$ & Space(10)
            inTxt$ = inTxt$ & Space(10)
            inTxt$ = inTxt$ & Space(10)
            inTxt$ = inTxt$ & Space(10)
            inTxt$ = inTxt$ & Space(10)
            inTxt$ = inTxt$ & Space(10)
            inTxt$ = inTxt$ & Space(20)
            inTxt$ = inTxt$ & Space(50)
            inTxt$ = inTxt$ & Space(50)
            inTxt$ = inTxt$ & Space(50)
            inTxt$ = inTxt$ & Space(50)
            
            Print #i, inTxt$
            RECSET(0).MoveNext
        Loop
        Close i
        MsgBox "Data Successfully Exported.", vbOKOnly, GetAppTitle
    Else
        MsgBox "Data Not Found.", vbOKOnly, GetAppTitle
    End If

    
End Sub
Private Sub btnopt_Click(Index As Integer)
    Call optmnu_Click(Index)
End Sub
Private Sub btnsel_Click(Index As Integer)
    flemnu_Click (Index)
End Sub
Private Sub cmbRpt_Click()

    Select Case cmbRpt.ListIndex
    Case 1:
        cmbType.ListIndex = 2
    Case 0:
        cmbType.ListIndex = 8
    Case Else:
        cmbType.ListIndex = 1
    End Select
    
End Sub

Private Sub Send_Rpt()

Dim txtSQL$
Dim stDate As String
Dim ppack As String
Dim EDate As String
Dim Status As String
Dim head_aline As String
Dim sMsg As String
Dim rcpt_name As String
Dim rcpt_addr As String
Dim supp_string As String
Dim frmTxt$, txtCon$
Dim iMrkt As Integer
Dim flag As Boolean
Dim lTrip  As Long
Dim frmGrpTxt$
Dim rptName As String
Dim rptTitle As String
Dim rptFileName As String
Dim sort() As String
Dim subfrmTxt() As String
Dim param() As String
Dim attachName As String
Dim i   As Integer
Dim j   As Integer
Dim vmsg    As Integer
Dim ssup As String
Dim third_correspondence As Boolean
Dim sstr    As String

'/////////////////////////////////////////////////////////////////////
'this proc create report to send as an email or fax message  to selected supplier
'/////////////////////////////////////////////////////////////////////
'On Error GoTo rpterr

    If lstCon.ListCount < 1 Then Exit Sub
    
    flag = False
    For i = 0 To lstSup.ListCount - 1
        If lstSup.Selected(i) = True Then
            flag = True
        End If
    Next i
    
    If flag = False Then
        MsgBox "Please select supplier(s) to send message to", vbOKOnly
        Exit Sub
    End If
    
    For i = 0 To 1
        If Not IsDate(DTPick(i).Value) Then
            Call MsgBox("Please enter valid Dates.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
    Next i
    
    ppack = lstCon.List(0)
    
    frmTxt$ = ""
    txtCon$ = ""
    DTPick(1).Value = Format(DateAdd("d", 1, DTPick(1).Value), gDateFmt)
    'convert date formats to crystal rpts date format
    stDate = "Date(" & Year(DTPick(0).Value) & ", " & Month(DTPick(0).Value) & ", " & day(DTPick(0).Value) & ")"
    EDate = "Date(" & Year(DTPick(1).Value) & ", " & Month(DTPick(1).Value) & ", " & day(DTPick(1).Value) & ")"
    DTPick(1).Value = Format(DateAdd("d", -1, DTPick(1).Value), gDateFmt)
            
    flag = 0
    For i = 0 To 5
        If chkStatus(i).Value = 1 Then
            If flag = 0 Then
                Status = chkStatus(i).Tag
                flag = 1
            Else
                Status = Status & ", " & chkStatus(i).Tag
            End If
        End If
    Next
    
    If flag = 0 Then
        Call MsgBox("At least one status field must be checked.", vbExclamation, GetAppTitle)
        Exit Sub
    End If
    
    'get market code
    If cmbMrkt.Text <> vALL Then
        iMrkt = cmbMrkt.ListIndex
    Else
        iMrkt = 0
    End If

    If lstSup.selCount = 1 Then
        vmsg = 7
    Else
        vmsg = MsgBox("Send Reports as Separate Messages?", vbYesNoCancel, "Confirm...")
    End If
 
    Select Case vmsg
    Case 6: 'separate msg (vbYES)
        For j = 0 To lstSup.ListCount - 1 'loop through each checked supplier (vbYes)
            supp_string = ""
            If lstSup.Selected(j) = True Then 'iv
                
                supp_string = lstSup.ItemData(j)
    
                Select Case cmbRpt.ListIndex
                Case 0:     'air list
                    For i = 0 To lstCon.ListCount - 1
                        If i = 0 Then
                            txtCon$ = lstCon.ItemData(i)
                            head_aline = head_aline & lstCon.List(i) & "/"
                        Else
                            txtCon$ = txtCon$ & ", " & lstCon.ItemData(i)
                            head_aline = head_aline & lstCon.List(i) & "/"
                        End If
                    Next i
                    If head_aline <> "" Then
                        head_aline = mId(head_aline, 1, Len(head_aline) - 1)
                    End If
                    frmTxt$ = "{trip_air.departure_date} >= " & stDate & " AND {trip_air.departure_date} < " & EDate & ""
                    frmTxt$ = frmTxt$ & " AND {trip_air.supplier_id} in [" & supp_string & "]"
                    frmTxt$ = frmTxt$ & " AND {trip_header.status1} in [" & Status & "]"
                        
                    If lbl(0).Tag = 0 Then
                        frmTxt$ = frmTxt$ & " AND {fit_trip_detail_supplier.contract_id} in [" & txtCon$ & "]"
                    ElseIf lbl(0).Tag = 1 Then
                        frmTxt$ = frmTxt$ & " AND {fit_trip_detail_supplier.package_id} in [" & txtCon$ & "]"
                    ElseIf lbl(0).Tag = 2 Then
                        frmTxt$ = frmTxt$ & " AND {tour.tour_id} in [" & lbl(1).Tag & "]"
                    End If
                    frmGrpTxt = ""

                    ReDim param(6)
                    param(1) = ""
                    If lbl(0).Tag <> 2 Then
                     param(1) = IIf(Len(Trim$(txtCon$)) > 0, txtCon$, "All")
                    End If
                    param(2) = Format(DTPick(0).Value, gDateFmt)
                    param(3) = Format(DTPick(1).Value, gDateFmt)
                    param(4) = IIf(Len(Trim$(Status)) > 0, Status, "All")
                    param(5) = IIf(Len(Trim$(head_aline)) > 0, head_aline, "All")
                    param(6) = ""
                    If lbl(0).Tag = 2 Then
                        param(6) = IIf(Len(Trim$(lbl(1).Tag)) > 0, lbl(1).Tag, "All")
                    End If
                    ReDim sort(0)
                    ReDim subfrmTxt(0)
                    attachName = GetId("MSG_ATTACH") & ".rtf"
                    If lbl(0).Tag = 0 Then
                        rptName = gRPTDIR & "package_air_list_New.rpt"
                        rptTitle = " Contract Activity Report - Air Passenger List"
                    ElseIf lbl(0).Tag = 1 Then
                        rptName = gRPTDIR & "package_air_list_New.rpt"
                        rptFileName = gRPTDIR & "package_air_list_New.rpt"
                        rptTitle = " Package Activity Report - Air Passenger List"
                    ElseIf lbl(0).Tag = 2 Then
                        rptName = gRPTDIR & "tour_air_list_New.rpt"
                        rptTitle = " Tour Activity Report - Air Passenger List"
                    End If
                    
                Case 1:     'hotel list
                    For i = 0 To lstCon.ListCount - 1
                        If i = 0 Then
                            txtCon$ = lstCon.ItemData(i)
                            head_aline = head_aline & lstCon.List(i) & "/"
                        Else
                            txtCon$ = txtCon$ & ", " & lstCon.ItemData(i)
                            head_aline = head_aline & lstCon.List(i) & "/"
                        End If
                    Next i
                    If head_aline <> "" Then
                        head_aline = mId(head_aline, 1, Len(head_aline) - 1)
                    End If
                    For i = 0 To lstSup.ListCount - 1
                        If lstSup.Selected(i) = True Then
                            ssup = ssup & lstSup.List(i)
                        End If
                    Next i
                    frmTxt$ = "(({fit_trip_supplier_view.detail_date} >= " & stDate & " AND {fit_trip_supplier_view.detail_date} < " & EDate & ") OR ({fit_trip_supplier_view.end_date} >= " & stDate & " AND {fit_trip_supplier_view.end_date} < " & EDate & "))"
                    If lbl(0).Tag = 0 Then
                        frmTxt$ = frmTxt$ & " AND {fit_trip_supplier_view.contract_id} in [" & lstCon.ItemData(j) & "]"
                    ElseIf lbl(0).Tag = 1 Then
                        frmTxt$ = frmTxt$ & " AND {fit_trip_supplier_view.package_id} in [" & txtCon$ & "]"
                    ElseIf lbl(0).Tag = 2 Then
                        frmTxt$ = frmTxt$ & " AND {fit_trip_supplier_view.package_id} in [" & txtCon$ & "]"
                        frmTxt$ = frmTxt$ & " AND {tour.tour_id} = " & lbl(1).Tag & ""
                    End If
                    frmTxt$ = frmTxt$ & " AND {fit_trip_supplier_view.supplier_id} IN [" & lstSup.ItemData(j) & "]"
                    If iMrkt > 0 Then
                        frmTxt$ = frmTxt$ & " AND {trip_header_view.market_code} in [" & iMrkt & "]"
                    End If
                    frmGrpTxt = ""
                    ReDim param(5)
                    param(1) = Format(DTPick(0).Value, gDateFmt)
                    param(2) = Format(DTPick(1).Value, gDateFmt)
                    param(3) = IIf(Len(Trim$(Status)) > 0, Status, "All")
                    param(4) = IIf(Len(Trim$(cmbMrkt.Text)) > 0, cmbMrkt.Text, "All")
                    param(5) = CStr("Hotel")
                    If lbl(0).Tag = 2 Then
                       ReDim Preserve param(7)
                       param(6) = IIf(Len(Trim$(head_aline)) > 0, head_aline, "All")
                       param(7) = IIf(Len(Trim$(lbl(1).Tag)) > 0, lbl(1).Tag, "All")
                    Else
                       ReDim Preserve param(6)
                       param(6) = IIf(Len(Trim$(head_aline)) > 0, head_aline, "All")
                    End If
                    ReDim sort(0)
                    ReDim subfrmTxt(0)
                    attachName = GetId("MSG_ATTACH") & ".doc"
                    If lbl(0).Tag = 0 Then
                        rptName = gRPTDIR & "contract_act_hotel.rpt"
                        rptTitle = "Contract Activity Report - Hotel List"
                    ElseIf lbl(0).Tag = 1 Then
                        rptName = gRPTDIR & "package_act_hotel.rpt"
                        rptTitle = "Package Activity Report - Hotel List"
                    ElseIf lbl(0).Tag = 2 Then
                        rptName = gRPTDIR & "tour_act_hotel.rpt"
                        rptTitle = "Tour Activity Report - Hotel List"
                    End If
                                 
                Case 2:     'Pax List
                    For i = 0 To lstCon.ListCount - 1
                        If i = 0 Then
                            txtCon$ = lstCon.ItemData(i)
                            head_aline = head_aline & lstCon.List(i) & "/"
                        Else
                            txtCon$ = txtCon$ & ", " & lstCon.ItemData(i)
                            head_aline = head_aline & lstCon.List(i) & "/"
                        End If
                    Next i
                    If head_aline <> "" Then
                        head_aline = mId(head_aline, 1, Len(head_aline) - 1)
                    End If
                    ReDim param(7)
                    param(1) = Format(DTPick(0).Value, gDateFmt)
                    param(2) = Format(DTPick(1).Value, gDateFmt)
                    param(3) = IIf(Len(Trim$(Status)) > 0, Status, "All")
                    param(4) = ""
                    param(5) = IIf(Len(Trim$(cmbMrkt.Text)) > 0, cmbMrkt.Text, "All")
                    param(6) = "hotel"
                    param(7) = IIf(Len(Trim$(ppack)) > 0, ppack, "All")
                    If lstSup.Selected(i) = True Then 'iv
                        ssup = ssup & lstSup.List(j)
                    End If
                    frmTxt$ = "(({fit_room_item_view.detail_date} >= " & stDate & " AND {fit_room_item_view.detail_date} < " & EDate & ") OR ({fit_room_item_view.end_date} >= " & stDate & " AND {fit_room_item_view.end_date} < " & EDate & "))"
                    If lbl(0).Tag = 0 Then
                       frmTxt$ = frmTxt$ & " AND {fit_room_item_view.contract_id} in [" & lstCon.ItemData(j) & "]"
                    Else
                       frmTxt$ = frmTxt$ & " AND {fit_room_item_view.package_id} in [" & txtCon$ & "]"
                       If cmbType.Text <> vALL Then
                           frmTxt$ = frmTxt$ & " AND {fit_room_item_view.supplier_code} = " & cmbType.ItemData(cmbType.ListIndex) & ""
                       End If
                       If lstSup.ListCount >= 1 Then
                           supp_string = 0
                           supp_string = lstSup.ItemData(j)
                           frmTxt$ = frmTxt$ & " AND {fit_room_item_view.supplier_id} IN [" & supp_string & "]"
                       End If
                    End If
                    frmTxt$ = frmTxt$ & " AND {trip_header_view.status1} in [" & Status & "]"
                    If iMrkt > 0 Then
                        frmTxt$ = frmTxt$ & " AND {trip_header_view.market_code} in [" & iMrkt & "]"
                    End If
                    If lbl(0).Tag = 2 Then
                        frmTxt$ = frmTxt$ & "   AND {tour.tour_id} IN [" & Trim$(mId(frmRptCon.Tag, 1, InStr(frmRptCon.Tag, "-") - 1)) & "]"
                    End If
                    frmGrpTxt = ""
                    attachName = GetId("MSG_ATTACH") & ".rtf"
                    If lbl(0).Tag = 0 Then
                        rptName = gRPTDIR & "contract_pax_list.rpt"
                        rptTitle = "Contract Activity Report - Pax List"
                        ReDim param(8)
                        param(1) = IIf(Len(Trim$(Status)) > 0, Status, "All")
                        param(2) = IIf(Len(Trim$(ssup)) > 0, ssup, "All")
                        param(3) = Format(DTPick(0).Value, gDateFmt)
                        param(4) = Format(DTPick(1).Value, gDateFmt)
                        param(5) = IIf(Len(Trim$(cmbMrkt.Text)) > 0, cmbMrkt.Text, "All")
                        param(6) = IIf(Len(Trim$(cmbType.Text)) > 0, cmbType.Text, "All")
                        param(7) = IIf(Len(Trim$(head_aline)) > 0, head_aline, "All")
                        param(8) = IIf(Len(Trim$(txtCon$)) > 0, txtCon$, "All")
                    ElseIf lbl(0).Tag = 1 Then
                        rptName = gRPTDIR & "package_pax_list.rpt"
                        rptTitle = "Package Activity Report - Pax List"
                    ElseIf lbl(0).Tag = 2 Then
                        rptName = gRPTDIR & "tour_pax_list.rpt"
                        rptTitle = "Tour Activity Report - Pax List"
                    End If
                Case 3: 'insurance
                        '????
                End Select
                
                Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                
                'write data into a message table
                lTrip = 0 'set varables for message.trip_id
                sMsg = "" 'message.message_source
                If lbl(0).Tag = 0 Then 'for contracts
                    lTrip = 0
                    sMsg = "C"
                ElseIf lbl(0).Tag = 1 Then 'packages
                    lTrip = lbl(1).Tag
                    sMsg = "P"
                ElseIf lbl(0).Tag = 2 Then 'tour
                    lTrip = lbl(1).Tag
                    sMsg = "T"
                End If
                rcpt_name = ""  'set var for message.recipient_name
                rcpt_addr = ""  'set var for message.recipient_address
            
                If supp_string > 0 Then
                    txtSQL$ = "SELECT third_party_id,name,e_mail,fax FROM supplier_message_view WHERE supplier_id = " & supp_string
                    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                        If RECSET(0)("third_party_id") > 0 And third_correspondence Then
                            txtSQL$ = "SELECT name, e_mail, fax FROM supplier_message_view WHERE supplier_id = " & RECSET(0)("third_party_id")
                            If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                                rcpt_name = RECSET(1)("name")
                                If RECSET(1)("e_mail") = "" Or vb6IsNull(RECSET(1)("e_mail")) = True Then
                                    rcpt_addr = RECSET(1)("fax")
                                Else
                                    rcpt_addr = RECSET(1)("e_mail")
                                End If
                            End If
                        Else
                            rcpt_name = RECSET(0)("name")
                            If RECSET(0)("e_mail") = " " Or vb6IsNull(RECSET(0)("e_mail")) = True Then
                                rcpt_addr = RECSET(0)("fax")
                            Else
                                rcpt_addr = RECSET(0)("e_mail")
                            End If
                        End If
                    End If
                End If
                Call SaveReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt(), rcpt_addr, sMsg, attachName)
                txtSQL$ = "INSERT INTO message (trip_id, message_id, supplier_id, date_sent, message_type,"
                txtSQL$ = txtSQL$ & " message_status, usr_id, message_subject, message_content, creation_date,"
                txtSQL$ = txtSQL$ & " message_code, attachment_name, recipient_name, recipient_address, message_source)"
                txtSQL$ = txtSQL$ & " VALUES (" & lTrip & "," & CDbl(GetId("MESSAGE")) & ", " & supp_string & ", '','O',"
                txtSQL$ = txtSQL$ & " 'Pending', '" & FixQuote(gUSRID) & "','" & FixQuote(cmbRpt.Text) & "','','" & Now & "',"
                txtSQL$ = txtSQL$ & " 1, '" & attachName & "','" & rcpt_name & "','" & rcpt_addr & "' , '" & sMsg & "')"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    Exit Sub
                End If
            End If
        Next j
      
    Case 7: 'One message (vbNO)
        Select Case cmbRpt.ListIndex
        Case 0:     'air list
            For i = 0 To lstCon.ListCount - 1
                If i = 0 Then
                    txtCon$ = lstCon.ItemData(i)
                    head_aline = head_aline & lstCon.List(i) & "/"
                Else
                    txtCon$ = txtCon$ & ", " & lstCon.ItemData(i)
                    head_aline = head_aline & lstCon.List(i) & "/"
                End If
            Next i
            If head_aline <> "" Then
                head_aline = mId(head_aline, 1, Len(head_aline) - 1)
            End If
            frmTxt$ = "{trip_air.departure_date} >= " & stDate & " AND {trip_air.departure_date} < " & EDate & ""
            'frmTxt$ = frmTxt$ & " AND {trip_air.supplier_id} in [" & supp_string & "]"
            frmTxt$ = frmTxt$ & " AND {trip_header.status1} in [" & Status & "]"
                    
            If lbl(0).Tag = 0 Then
                frmTxt$ = frmTxt$ & " AND {fit_trip_detail_supplier.contract_id} in [" & txtCon$ & "]"
            ElseIf lbl(0).Tag = 1 Then
                frmTxt$ = frmTxt$ & " AND {fit_trip_detail_supplier.package_id} in [" & lstCon.ItemData(j) & "]"
            ElseIf lbl(0).Tag = 2 Then
                frmTxt$ = frmTxt$ & " AND {tour.tour_id} in [" & lbl(1).Tag & "]"
            End If
            frmGrpTxt = ""
            ReDim param(5)
            param(1) = CStr(txtCon$)
            param(2) = Format(DTPick(0).Value, gDateFmt)
            param(3) = Format(DTPick(1).Value, gDateFmt)
            param(4) = IIf(Len(Trim$(Status)) > 0, Status, "All")
            param(5) = IIf(Len(Trim$(head_aline)) > 0, head_aline, "All")
            If lbl(0).Tag = 2 Then
                ReDim Preserve param(6)
                param(6) = IIf(Len(Trim$(lbl(1).Tag)) > 0, lbl(1).Tag, "All")
            End If
            attachName = GetId("MSG_ATTACH") & ".rtf"
            If lbl(0).Tag = 0 Then
                rptName = gRPTDIR & "package_air_list_New.rpt"
                rptTitle = " Contract Activity Report - Air Passenger List"
            ElseIf lbl(0).Tag = 1 Then
                rptName = gRPTDIR & "package_air_list_New.rpt"
                rptTitle = " Package Activity Report - Air Passenger List"
            ElseIf lbl(0).Tag = 2 Then
                rptName = gRPTDIR & "tour_air_list_New.rpt"
                rptTitle = " Tour Activity Report - Air Passenger List"
            End If
                
        Case 1:     'hotel list
            For i = 0 To lstCon.ListCount - 1
                If i = 0 Then
                    txtCon$ = lstCon.ItemData(i)
                    head_aline = head_aline & lstCon.List(i) & "/"
                Else
                    txtCon$ = txtCon$ & ", " & lstCon.ItemData(i)
                    head_aline = head_aline & lstCon.List(i) & "/"
                End If
            Next i
            If head_aline <> "" Then
                head_aline = mId(head_aline, 1, Len(head_aline) - 1)
            End If
            For i = 0 To lstSup.ListCount - 1
                If lstSup.Selected(i) = True Then 'iv
                    If i = 0 Then
                        ssup = ssup & lstSup.List(i) & "/"
                    Else
                        ssup = ssup & lstSup.List(i) & "/"
                    End If
                End If
            Next i
            If ssup <> "" Then
                ssup = mId(ssup, 1, Len(ssup) - 1)
            Else
                ssup = "All"
            End If
            frmTxt$ = "(({fit_trip_supplier_view.detail_date} >= " & stDate & " AND {fit_trip_supplier_view.detail_date} < " & EDate & ") OR ({fit_trip_supplier_view.end_date} >= " & stDate & " AND {fit_trip_supplier_view.end_date} < " & EDate & "))"
            If lbl(0).Tag = 0 Then
                frmTxt$ = frmTxt$ & " AND {fit_trip_supplier_view.contract_id} in [" & txtCon$ & "]"
            ElseIf lbl(0).Tag = 1 Then
                frmTxt$ = frmTxt$ & " AND {fit_trip_supplier_view.package_id} in [" & txtCon$ & "]"
            ElseIf lbl(0).Tag = 2 Then
                frmTxt$ = frmTxt$ & " AND {fit_trip_supplier_view.package_id} in [" & txtCon$ & "]"
                frmTxt$ = frmTxt$ & " AND {tour.tour_id} = " & lbl(1).Tag & ""
            End If
            If lstSup.ListCount >= 1 Then
                supp_string = ""
                For i = 0 To lstSup.ListCount - 1
                    If lstSup.Selected(i) = True Then 'iv
                    supp_string = supp_string & lstSup.ItemData(i) & ","
                    End If
                Next i
                supp_string = mId(supp_string, 1, Len(supp_string) - 1)
                frmTxt$ = frmTxt$ & " AND {fit_trip_supplier_view.supplier_id} IN [" & supp_string & "]"
            End If
            frmTxt$ = frmTxt$ & " AND {trip_header_view.status1} in [" & Status & "]"
            If iMrkt > 0 Then
                frmTxt$ = frmTxt$ & " AND {trip_header_view.market_code} in [" & iMrkt & "]"
            End If
            frmGrpTxt = ""
            ReDim param(6)
            param(1) = Format(DTPick(0).Value, gDateFmt)
            param(2) = Format(DTPick(1).Value, gDateFmt)
            param(3) = IIf(Len(Trim$(Status)) > 0, Status, "All")
            param(4) = IIf(Len(Trim$(ssup)) > 0, ssup, "All")
            param(5) = IIf(Len(Trim$(cmbMrkt.Text)) > 0, cmbMrkt.Text, "All")
            param(6) = "Hotel"
                    
            If lbl(0).Tag = 2 Then
                ReDim Preserve param(8)
                param(7) = IIf(Len(Trim$(head_aline)) > 0, head_aline, "All")
                param(8) = IIf(Len(Trim$(lbl(1).Tag)) > 0, lbl(1).Tag, "All")
            Else
                ReDim Preserve param(7)
                param(7) = IIf(Len(Trim$(head_aline)) > 0, head_aline, "All")
            End If
            ReDim sort(0)
            ReDim subfrmTxt(0)
            attachName = GetId("MSG_ATTACH") & ".rtf"
            If lbl(0).Tag = 0 Then
                rptName = gRPTDIR & "contract_act_hotel.rpt"
                rptTitle = "Contract Activity Report - Hotel List"
            ElseIf lbl(0).Tag = 1 Then
                rptName = gRPTDIR & "package_act_hotel.rpt"
                rptTitle = "Package Activity Report - Hotel List"
            ElseIf lbl(0).Tag = 2 Then
                rptName = gRPTDIR & "tour_act_hotel.rpt"
                rptTitle = "Tour Activity Report - Hotel List"
            End If
                             
        Case 2:     'Pax List
            For i = 0 To lstCon.ListCount - 1
                If i = 0 Then
                    txtCon$ = lstCon.ItemData(i)
                    head_aline = head_aline & lstCon.List(i) & "/"
                Else
                    txtCon$ = txtCon$ & ", " & lstCon.ItemData(i)
                    head_aline = head_aline & lstCon.List(i) & "/"
                End If
            Next i
            If head_aline <> "" Then
                head_aline = mId(head_aline, 1, Len(head_aline) - 1)
            End If
                    
            For i = 0 To lstSup.ListCount - 1
                If lstSup.Selected(i) = True Then 'iv
                    If i = 0 Then
                        ssup = ssup & lstSup.List(i) & "/"
                    Else
                        ssup = ssup & lstSup.List(i) & "/"
                    End If
                End If
            Next i
            If ssup <> "" Then
               ssup = mId(ssup, 1, Len(ssup) - 1)
            Else
               ssup = "All"
            End If
            ReDim param(7)
            param(1) = Format(DTPick(0).Value, gDateFmt)
            param(2) = Format(DTPick(1).Value, gDateFmt)
            param(3) = IIf(Len(Trim$(Status)) > 0, Status, "All")
            param(4) = IIf(Len(Trim$(ssup)) > 0, ssup, "All")
            param(5) = IIf(Len(Trim$(cmbMrkt.Text)) > 0, cmbMrkt.Text, "All")
            param(6) = IIf(Len(Trim$(cmbType.Text)) > 0, cmbType.Text, "All")
            param(7) = IIf(Len(Trim$(head_aline)) > 0, head_aline, "All")
            frmTxt$ = "(({fit_room_item_view.detail_date} >= " & stDate & " AND {fit_room_item_view.detail_date} < " & EDate & ") OR ({fit_room_item_view.end_date} >= " & stDate & " AND {fit_room_item_view.end_date} < " & EDate & "))"
            If lbl(0).Tag = 0 Then
                frmTxt$ = frmTxt$ & " AND {fit_room_item_view.contract_id} in [" & txtCon$ & "]"
            Else
                frmTxt$ = frmTxt$ & " AND {fit_room_item_view.package_id} in [" & txtCon$ & "]"
                If cmbType.Text <> vALL Then
                    frmTxt$ = frmTxt$ & " AND {fit_room_item_view.supplier_code} = " & cmbType.ItemData(cmbType.ListIndex) & ""
                End If
            End If
            frmTxt$ = frmTxt$ & " AND {trip_header_view.status1} in [" & Status & "]"
            If iMrkt > 0 Then
                frmTxt$ = frmTxt$ & " AND {trip_header_view.market_code} in [" & iMrkt & "]"
            End If
            If lbl(0).Tag = 2 Then
                frmTxt$ = frmTxt$ & "   AND {tour.tour_id} IN [" & Trim$(mId(frmRptCon.Tag, 1, InStr(frmRptCon.Tag, "-") - 1)) & "]"
            End If
            frmGrpTxt = ""
            ReDim param(0)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            attachName = GetId("MSG_ATTACH") & ".rtf"
            If lbl(0).Tag = 0 Then
                rptName = gRPTDIR & "contract_pax_list.rpt"
                rptTitle = "Contract Activity Report - Pax List"
                ReDim param(8)
                param(1) = IIf(Len(Trim$(Status)) > 0, Status, "All")
                param(2) = IIf(Len(Trim$(ssup)) > 0, ssup, "All")
                param(3) = Format(DTPick(0).Value, gDateFmt)
                param(4) = Format(DTPick(1).Value, gDateFmt)
                param(5) = IIf(Len(Trim$(cmbMrkt.Text)) > 0, cmbMrkt.Text, "All")
                param(6) = IIf(Len(Trim$(cmbType.Text)) > 0, cmbType.Text, "All")
                param(7) = IIf(Len(Trim$(head_aline)) > 0, head_aline, "All")
                param(8) = IIf(Len(Trim$(txtCon$)) > 0, txtCon$, "All")
            ElseIf lbl(0).Tag = 1 Then
                rptName = gRPTDIR & "package_pax_list.rpt"
                rptTitle = "Package Activity Report - Pax List"
            ElseIf lbl(0).Tag = 2 Then
                rptName = gRPTDIR & "tour_pax_list.rpt"
                rptTitle = "Tour Activity Report - Pax List"
            End If
            Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
        End Select
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
      
        'write data into a message table
        lTrip = 0 'set varables for message.trip_id
        sMsg = "" 'message.message_source
        If lbl(0).Tag = 0 Then 'for contracts
            lTrip = 0
            sMsg = ""
        ElseIf lbl(0).Tag = 1 Then 'packages
            lTrip = lbl(1).Tag
            sMsg = "P"
        ElseIf lbl(0).Tag = 2 Then 'tour
            lTrip = lbl(1).Tag
            sMsg = "T"
        End If
        If lstSup.selCount = 1 Then 'for only one supplier
            If lstSup.ListCount >= 1 Then
                supp_string = 0
                For i = 0 To lstSup.ListCount - 1
                    If lstSup.Selected(i) = True Then
                        supp_string = lstSup.ItemData(i)
                    End If
                Next i
            End If
            Call SaveReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt(), rcpt_addr, sMsg, attachName)
            
            txtSQL$ = "SELECT third_party_id,name,e_mail,fax FROM supplier_message_view WHERE supplier_id = " & supp_string
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                If RECSET(0)("third_party_id") > 0 And third_correspondence Then
                    txtSQL$ = "SELECT name, e_mail, fax FROM supplier_message_view WHERE supplier_id = " & RECSET(0)("third_party_id")
                    If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                        rcpt_name = RECSET(1)("name")
                        If RECSET(1)("e_mail") = "" Or vb6IsNull(RECSET(1)("e_mail")) = True Then
                            rcpt_addr = RECSET(1)("fax")
                        Else
                            rcpt_addr = RECSET(1)("e_mail")
                        End If
                    End If
                Else
                    rcpt_name = RECSET(0)("name")
                    If RECSET(0)("e_mail") = " " Or vb6IsNull(RECSET(0)("e_mail")) = True Then
                        rcpt_addr = RECSET(0)("fax")
                    Else
                        rcpt_addr = RECSET(0)("e_mail")
                    End If
                End If
            End If
            txtSQL$ = "INSERT INTO message (trip_id, message_id, supplier_id, date_sent, message_type,"
            txtSQL$ = txtSQL$ & " message_status, usr_id, message_subject, message_content, creation_date,"
            txtSQL$ = txtSQL$ & " message_code, attachment_name, recipient_name, recipient_address, message_source)"
            txtSQL$ = txtSQL$ & " VALUES (" & lTrip & "," & CDbl(GetId("MESSAGE")) & ", " & supp_string & ", '','O',"
            txtSQL$ = txtSQL$ & " 'Pending', '" & FixQuote(gUSRID) & "','" & FixQuote(cmbRpt.Text) & "','','" & Now & "',"
            txtSQL$ = txtSQL$ & " 1, '" & attachName & "','" & rcpt_name & "','" & rcpt_addr & "' , '" & sMsg & "')"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                Exit Sub
            End If
            
        Else 'for one msg with several suppliers checked
            txtSQL$ = "INSERT INTO message (trip_id, message_id, supplier_id, date_sent, message_type,"
            txtSQL$ = txtSQL$ & " message_status, usr_id, message_subject, message_content, creation_date,"
            txtSQL$ = txtSQL$ & " message_code, attachment_name, recipient_name, recipient_address, message_source)"
            txtSQL$ = txtSQL$ & " VALUES (" & lTrip & ", " & CDbl(GetId("MESSAGE")) & ", '', '','O',"
            txtSQL$ = txtSQL$ & " 'Pending', '" & FixQuote(gUSRID) & "','" & FixQuote(cmbRpt.Text) & "','','" & Now & "',"
            txtSQL$ = txtSQL$ & " 1, '" & attachName & "','','' , '" & sMsg & "')"
            If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                Exit Sub
            End If
        End If
    Case 2: 'vbCansel
        Exit Sub
    End Select

    load frmMessage
    frmMessage.tagData = lTrip
    frmMessage.lbl(0).Tag = lbl(0).Tag
    If lbl(0).Tag = 0 Then
        sstr = " Contract # "
    ElseIf lbl(0).Tag = 1 Then
        sstr = " Package # "
    ElseIf lbl(0).Tag = 2 Then
        sstr = " Tour # "
    End If
    frmMessage.Caption = frmMessage.Caption & " [" & sstr & lTrip & "]"
    frmMessage.Show vbModal
End Sub

Private Sub dtPick_LostFocus(Index As Integer)
    If CDate(DTPick(1).Value) < CDate(DTPick(0).Value) Then
        DTPick(1).Value = Format(DTPick(0).Value, gDateFmt)
    End If
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$
Dim stDate As String
Dim EDate As String
Dim Status As String
Dim head_aline As String
Dim frmTxt$, txtCon$
Dim iMrkt As Integer
Dim flag As Boolean
Dim frmGrpTxt$
Dim rptName As String
Dim rptTitle As String
Dim sort() As String
Dim subfrmTxt() As String
Dim param() As String
Dim i   As Integer
Dim ssup As String
Dim supp_string As String

    head_aline = ""
    Select Case Index
    Case 0:    'run report
        If lstCon.ListCount < 1 Then Exit Sub
        For i = 0 To 1
            If Not IsDate(DTPick(i).Value) Then
                Call MsgBox("Please enter valid Dates.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        Next i
        frmTxt$ = ""
        txtCon$ = ""
        DTPick(1).Value = Format(DateAdd("d", 1, DTPick(1).Value), gDateFmt)
        'convert date formats to crystal rpts date format
        stDate = "Date(" & Year(DTPick(0).Value) & ", " & Month(DTPick(0).Value) & ", " & day(DTPick(0).Value) & ")"
        EDate = "Date(" & Year(DTPick(1).Value) & ", " & Month(DTPick(1).Value) & ", " & day(DTPick(1).Value) & ")"
        DTPick(1).Value = Format(DateAdd("d", -1, DTPick(1).Value), gDateFmt)
        
        flag = 0
        For i = 0 To 5
            If chkStatus(i).Value = 1 Then
                If flag = 0 Then
                    Status = chkStatus(i).Tag
                    flag = 1
                Else
                    Status = Status & ", " & chkStatus(i).Tag
                End If
            End If
        Next
        If flag = 0 Then
            Call MsgBox("At least one status field must be checked.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        'get market code
        If cmbMrkt.Text <> vALL Then
            iMrkt = cmbMrkt.ItemData(cmbMrkt.ListIndex)
        Else
            iMrkt = 0
        End If
        
        Select Case cmbRpt.ListIndex
        Case 0:     'air list
            For i = 0 To lstCon.ListCount - 1
                If i = 0 Then
                    txtCon$ = lstCon.ItemData(i)
                    head_aline = head_aline & lstCon.List(i) & "/"
                Else
                    txtCon$ = txtCon$ & ", " & lstCon.ItemData(i)
                    head_aline = head_aline & lstCon.List(i) & "/"
                End If
            Next i
            If head_aline <> "" Then
                head_aline = mId(head_aline, 1, Len(head_aline) - 1)
            End If
            
            frmTxt$ = "{trip_air.departure_date} >= " & stDate & " AND {trip_air.departure_date} < " & EDate & ""
            frmTxt$ = frmTxt$ & " AND {trip_header.status1} in [" & Status & "]"
            
            If lbl(0).Tag = 0 Then
                frmTxt$ = frmTxt$ & " AND {fit_trip_detail_supplier.contract_id} in [" & txtCon$ & "]"
            ElseIf lbl(0).Tag = 1 Then
                frmTxt$ = frmTxt$ & " AND {fit_trip_detail_supplier.package_id} in [" & txtCon$ & "]"
            ElseIf lbl(0).Tag = 2 Then
                frmTxt$ = frmTxt$ & " AND {tour.tour_id} in [" & lbl(1).Tag & "]"
            End If
            frmGrpTxt = ""
            ReDim param(5)
            param(1) = ""
            If lbl(0).Tag <> 2 Then
             param(1) = IIf(Len(Trim$(txtCon$)) > 0, txtCon$, "All")
            End If
            param(2) = Format(DTPick(0).Value, gDateFmt)
            param(3) = Format(DTPick(1).Value, gDateFmt)
            param(4) = IIf(Len(Trim$(Status)) > 0, Status, "All")
            param(5) = IIf(Len(Trim$(head_aline)) > 0, head_aline, "All")
            If lbl(0).Tag = 2 Then
                ReDim Preserve param(6)
                param(6) = IIf(Len(Trim$(lbl(1).Tag)) > 0, lbl(1).Tag, "All")
            End If
            ReDim sort(0)
            ReDim subfrmTxt(0)
            
            If lbl(0).Tag = 0 Then
                rptName = gRPTDIR & "package_air_list_New.rpt"
                rptTitle = "Contract Activity Report - Air Passenger List"
            ElseIf lbl(0).Tag = 1 Then
                rptName = gRPTDIR & "package_air_list_New.rpt"
                rptTitle = "Package Activity Report - Air Passenger List"
            ElseIf lbl(0).Tag = 2 Then
                rptName = gRPTDIR & "tour_air_list_New.rpt"
                rptTitle = "Tour Activity Report - Air Passenger List"
            End If
        
        Case 1:     'hotel list
            For i = 0 To lstCon.ListCount - 1
                If i = 0 Then
                    txtCon$ = lstCon.ItemData(i)
                    head_aline = head_aline & lstCon.List(i) & "/"
                Else
                    txtCon$ = txtCon$ & ", " & lstCon.ItemData(i)
                    head_aline = head_aline & lstCon.List(i) & "/"
                End If
            Next i
            If head_aline <> "" Then
                head_aline = mId(head_aline, 1, Len(head_aline) - 1)
            End If
            For i = 0 To lstSup.ListCount - 1
                If lstSup.Selected(i) = True Then 'iv
                    If i = 0 Then
                        ssup = ssup & lstSup.List(i) & "/"
                    Else
                        ssup = ssup & lstSup.List(i) & "/"
                    End If
                End If
            Next i
            If ssup <> "" Then
                ssup = mId(ssup, 1, Len(ssup) - 1)
            Else
                ssup = "All"
            End If
            If lbl(0).Tag = 0 Then
                If chkOver.Value = checked Then
                    frmTxt$ = "(({fit_trip_supplier_view.detail_date} >= " & stDate & " AND {fit_trip_supplier_view.detail_date} < " & EDate & ") OR ({fit_trip_supplier_view.end_date} >= " & stDate & " AND {fit_trip_supplier_view.end_date} < " & EDate & "))"
                Else
                    frmTxt$ = "{fit_trip_supplier_view.detail_date} >= " & stDate & " AND {fit_trip_supplier_view.detail_date} <= Date(" & Year(DateAdd("d", 1, DTPick(1).Value)) & ", " & Month(DateAdd("d", 1, DTPick(1).Value)) & ", " & day(DateAdd("d", 1, DTPick(1).Value)) & ")"
                End If
                frmTxt$ = frmTxt$ & " AND {fit_trip_supplier_view.contract_id} in [" & txtCon$ & "]"
            ElseIf lbl(0).Tag = 1 Then
                If chkOver.Value = checked Then
                    frmTxt$ = "(({fit_trip_supplier_view.detail_date} >= " & stDate & " AND {fit_trip_supplier_view.detail_date} < " & EDate & ") OR ({fit_trip_supplier_view.end_date} >= " & stDate & " AND {fit_trip_supplier_view.end_date} < " & EDate & "))"
                Else
                    frmTxt$ = "{fit_trip_supplier_view.detail_date} >= " & stDate & " AND {fit_trip_supplier_view.detail_date} <= Date(" & Year(DateAdd("d", 1, DTPick(1).Value)) & ", " & Month(DateAdd("d", 1, DTPick(1).Value)) & ", " & day(DateAdd("d", 1, DTPick(1).Value)) & ")"
                End If
                frmTxt$ = frmTxt$ & " AND {fit_trip_supplier_view.package_id} in [" & txtCon$ & "]"
            ElseIf lbl(0).Tag = 2 Then
                If chkOver.Value = checked Then
                    frmTxt$ = "(({fit_room_item_view.detail_date} >= " & stDate & " AND {fit_room_item_view.detail_date} < " & EDate & ") OR ({fit_room_item_view.end_date} >= " & stDate & " AND {fit_room_item_view.end_date} < " & EDate & "))"
                Else
                    frmTxt$ = "{fit_trip_supplier_view.detail_date} >= " & stDate & " AND {fit_trip_supplier_view.detail_date} <= Date(" & Year(DateAdd("d", 1, DTPick(1).Value)) & ", " & Month(DateAdd("d", 1, DTPick(1).Value)) & ", " & day(DateAdd("d", 1, DTPick(1).Value)) & ")"
                End If
                frmTxt$ = frmTxt$ & " AND {fit_room_item_view.package_id} in [" & txtCon$ & "]"
                frmTxt$ = frmTxt$ & " AND {tour.tour_id} = " & lbl(1).Tag & ""
                
            End If
            If lstSup.ListCount >= 1 Then
                supp_string = ""
                For i = 0 To lstSup.ListCount - 1
                    If lstSup.Selected(i) = True Then 'iv
                        supp_string = supp_string & lstSup.ItemData(i) & ","
                    End If
                Next i
                If supp_string <> "" Then
                    supp_string = mId(supp_string, 1, Len(supp_string) - 1)
                End If
                If lbl(0).Tag = 1 Then
                    frmTxt$ = frmTxt$ & " AND {fit_trip_supplier_view.supplier_id} IN [" & supp_string & "]"
                Else
                    frmTxt$ = frmTxt$ & " AND {fit_trip_supplier_view.supplier_id} IN [" & supp_string & "]"
                End If
            End If
            frmTxt$ = frmTxt$ & " AND {trip_header_view.status1} in [" & Status & "]"
            If iMrkt > 0 Then
                frmTxt$ = frmTxt$ & " AND {trip_header_view.market_code} in [" & iMrkt & "]"
            End If
            frmGrpTxt = ""
            ReDim param(6)
            param(1) = CStr(Format(DTPick(0).Value, gDateFmt))
            param(2) = CStr(Format(DTPick(1).Value, gDateFmt))
            param(3) = IIf(Len(Trim$(Status)) > 0, Status, "All")
            param(4) = IIf(Len(Trim$(ssup)) > 0, ssup, "All")
            param(5) = IIf(Len(Trim$(cmbMrkt.Text)) > 0, cmbMrkt.Text, "All")
            param(6) = CStr("Hotel")
            
            If lbl(0).Tag = 2 Then
                ReDim Preserve param(8)
                param(7) = IIf(Len(Trim$(head_aline)) > 0, head_aline, "All")
                param(8) = IIf(Len(Trim$(lbl(1).Tag)) > 0, lbl(1).Tag, "All")
            Else
                ReDim Preserve param(7)
                param(7) = IIf(Len(Trim$(head_aline)) > 0, head_aline, "All")
            End If
            ReDim sort(0)
            ReDim subfrmTxt(0)
            
            If lbl(0).Tag = 0 Then
                rptName = gRPTDIR & "contract_act_hotel.rpt"
                rptTitle = "Contract Activity Report - Hotel List"
            ElseIf lbl(0).Tag = 1 Then
                rptName = gRPTDIR & "package_act_hotel.rpt"
                rptTitle = "Package Activity Report - Hotel List"
            ElseIf lbl(0).Tag = 2 Then
                rptName = gRPTDIR & "tour_act_hotel.rpt"
                rptTitle = "Tour Activity Report - Hotel List"
            End If
                     
        Case 2:     'Pax List
            For i = 0 To lstCon.ListCount - 1
                If i = 0 Then
                    txtCon$ = lstCon.ItemData(i)
                    head_aline = head_aline & "(" & lstCon.ItemData(i) & ")" & lstCon.List(i) & "/"
                Else
                    txtCon$ = txtCon$ & ", " & lstCon.ItemData(i)
                    head_aline = head_aline & "(" & lstCon.ItemData(i) & ")" & lstCon.List(i) & "/"
                End If
            Next i
            If head_aline <> "" Then
                head_aline = mId(head_aline, 1, Len(head_aline) - 1)
            End If
            
            For i = 0 To lstSup.ListCount - 1
                If lstSup.Selected(i) = True Then 'iv
                    If i = 0 Then
                        ssup = ssup & lstSup.List(i) & "/"
                    Else
                        ssup = ssup & lstSup.List(i) & "/"
                    End If
                End If
            Next i
            If ssup <> "" Then
                ssup = mId(ssup, 1, Len(head_aline) - 1)
            Else
                ssup = "All"
            End If
            
            If chkOver.Value = checked Then
                frmTxt$ = "(({fit_room_item_view.detail_date} >= " & stDate & " AND {fit_room_item_view.detail_date} < " & EDate & ") OR ({fit_room_item_view.end_date} >= " & stDate & " AND {fit_room_item_view.end_date} < " & EDate & "))"
            Else
                frmTxt$ = "{fit_room_item_view.detail_date} >= " & stDate & " AND {fit_room_item_view.detail_date} < Date(" & Year(DateAdd("d", 1, DTPick(1).Value)) & ", " & Month(DateAdd("d", 1, DTPick(1).Value)) & ", " & day(DateAdd("d", 1, DTPick(1).Value)) & ")"
            End If
            If lbl(0).Tag = 0 Then
                frmTxt$ = frmTxt$ & " AND {fit_room_item_view.contract_id} in [" & txtCon$ & "]"
            Else
                'KC Mod  - check if package is a sub package type
                If lbl(0).Tag = 1 Then
                    txtSQL$ = "SELECT pckg_type FROM package_header WHERE pckg_type = 1 and package_id = " & txtCon$
                    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                        frmTxt$ = frmTxt$ & " AND {fit_room_item_view.sub_package_id} in [" & txtCon$ & "]"
                    Else
                        frmTxt$ = frmTxt$ & " AND {fit_room_item_view.package_id} in [" & txtCon$ & "]"
                    End If
                Else
                    frmTxt$ = frmTxt$ & " AND {fit_room_item_view.package_id} in [" & txtCon$ & "]"
                End If
                If cmbType.Text <> vALL Then
                    frmTxt$ = frmTxt$ & " AND {fit_room_item_view.supplier_code} = " & cmbType.ItemData(cmbType.ListIndex) & ""
                End If
                If cmbType.ListIndex <> 1 Then
                    If lstSup.ListCount >= 1 Then
                        supp_string = ""
                        For i = 0 To lstSup.ListCount - 1
                            If lstSup.Selected(i) = True Then
                                supp_string = supp_string & lstSup.ItemData(i) & ","
                            End If
                        Next i
                        If supp_string <> "" Then
                            supp_string = mId(supp_string, 1, Len(supp_string) - 1)
                            frmTxt$ = frmTxt$ & " AND {fit_room_item_view.supplier_id} IN [" & supp_string & "]"
                        End If
                    End If
                End If
            End If
            frmTxt$ = frmTxt$ & " AND {trip_header_view.status1} in [" & Status & "]"
            If iMrkt > 0 Then
                frmTxt$ = frmTxt$ & " AND {trip_header_view.market_code} in [" & iMrkt & "]"
            End If
            If lbl(0).Tag = 2 Then
                frmTxt$ = frmTxt$ & "   AND {tour.tour_id} IN [" & Trim$(mId(frmRptCon.Tag, 1, InStr(frmRptCon.Tag, "-") - 1)) & "]"
            End If
            frmGrpTxt = ""
            ReDim param(7)
            'param(3) = Format(dtPick(0).Value, gDateFmt)
            'param(4) = Format(dtPick(1).Value, gDateFmt)
            'param(1) = IIf(Len(Trim$(status)) > 0, status, "All")
            'param(2) = IIf(Len(Trim$(ssup)) > 0, ssup, "All")
            param(1) = Format(DTPick(0).Value, gDateFmt)
            param(2) = Format(DTPick(1).Value, gDateFmt)
            param(3) = IIf(Len(Trim$(Status)) > 0, Status, "All")
            param(4) = IIf(Len(Trim$(ssup)) > 0, ssup, "All")
            param(5) = IIf(Len(Trim$(cmbMrkt.Text)) > 0, cmbMrkt.Text, "All")
            param(6) = IIf(Len(Trim$(cmbType.Text)) > 0, cmbType.Text, "All")
            param(7) = IIf(Len(Trim$(head_aline)) > 0, head_aline, "All")
            ReDim sort(0)
            ReDim subfrmTxt(0)
            If lbl(0).Tag = 0 Then
                rptName = gRPTDIR & "contract_pax_list.rpt"
                rptTitle = "Contract Activity Report - Pax List"
                ReDim param(8)
                param(1) = IIf(Len(Trim$(Status)) > 0, Status, "All")
                param(2) = IIf(Len(Trim$(ssup)) > 0, ssup, "All")
                param(3) = Format(DTPick(0).Value, gDateFmt)
                param(4) = Format(DTPick(1).Value, gDateFmt)
                param(5) = IIf(Len(Trim$(cmbMrkt.Text)) > 0, cmbMrkt.Text, "All")
                param(6) = IIf(Len(Trim$(cmbType.Text)) > 0, cmbType.Text, "All")
                param(7) = IIf(Len(Trim$(head_aline)) > 0, head_aline, "All")
                param(8) = IIf(Len(Trim$(txtCon$)) > 0, txtCon$, "All")
            ElseIf lbl(0).Tag = 1 Then
                rptName = gRPTDIR & "package_pax_list.rpt"
                rptTitle = "Package Activity Report - Pax List"
            ElseIf lbl(0).Tag = 2 Then
                rptName = gRPTDIR & "tour_pax_list.rpt"
                rptTitle = "Tour Activity Report - Pax List"
            End If

        Case 3:     'Insurance List
            For i = 0 To lstCon.ListCount - 1
                If i = 0 Then
                    txtCon$ = lstCon.ItemData(i)
                    head_aline = head_aline & lstCon.List(i) & "/"
                Else
                    txtCon$ = txtCon$ & ", " & lstCon.ItemData(i)
                    head_aline = head_aline & lstCon.List(i) & "/"
                End If
            Next i
            If head_aline <> "" Then
                head_aline = mId(head_aline, 1, Len(head_aline) - 1)
            End If
            For i = 0 To lstSup.ListCount - 1
                If lstSup.Selected(i) = True Then 'iv
                    If i = 0 Then
                        ssup = ssup & lstSup.List(i) & "/"
                    Else
                        ssup = ssup & lstSup.List(i) & "/"
                    End If
                End If
            Next i
            If ssup <> "" Then
                ssup = mId(ssup, 1, Len(ssup) - 1)
            Else
                ssup = "All"
            End If
            
            frmTxt$ = "{trip_header.option_date} >= " & stDate & " AND {trip_header.option_date} <= " & EDate
            frmTxt$ = frmTxt$ & " AND {fit_trip_detail_supplier.contract_id} in [" & txtCon$ & "]"
            
            If iMrkt > 0 Then
                frmTxt$ = frmTxt$ & " AND {trip_header.market_code} in [" & iMrkt & "]"
            End If
            frmTxt$ = frmTxt$ & " AND {trip_header.status1} in [" & Status & "]"
            frmGrpTxt = ""
            
            ReDim param(6)
            param(1) = CStr(Format(DTPick(0).Value, gDateFmt))
            param(2) = CStr(Format(DTPick(1).Value, gDateFmt))
            param(3) = IIf(Len(Trim$(Status)) > 0, Status, "All")
            param(4) = IIf(Len(Trim$(ssup)) > 0, ssup, "All")
            param(5) = IIf(Len(Trim$(cmbMrkt.Text)) > 0, cmbMrkt.Text, "All")
            param(6) = IIf(Len(Trim$(head_aline)) > 0, head_aline, "All")
            ReDim sort(0)
            ReDim subfrmTxt(0)
            rptName = gRPTDIR & "contract_insurance.rpt"
            rptTitle = "Insurance Report"
            
        End Select

        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())  'print preview
    Case 2: 'send
        Call Send_Rpt
    Case 4: 'Cancel
        Unload Me
        Exit Sub
    End Select

End Sub

Private Sub Form_Activate()
Dim txtSQL$
Dim sPack As String
Dim flag As Boolean
Dim i   As Integer

    If Loading Then
        If lbl(0).Tag = 0 Then
            mnu(1).enabled = True
            fra.Caption = "&Contracts:"
            lbl(5).Visible = False
            btnOpt(0).enabled = True
            btnOpt(1).enabled = True
            btnOpt(0).Visible = True
            btnOpt(1).Visible = True
            lstCon.clear
            If CDbl(lbl(1).Tag) > 0 Then
                lstCon.AddItem lbl(1).Caption
                lstCon.ItemData(lstCon.NewIndex) = lbl(1).Tag
            End If
            cmbRpt.clear
            cmbRpt.AddItem "Air List"
            cmbRpt.AddItem "Hotel List"
            cmbRpt.AddItem "Pax List"
            cmbRpt.AddItem "Insurance List"
            cmbRpt.ListIndex = 2
        ElseIf lbl(0).Tag = 1 Then
            mnu(1).enabled = False
            fra.Caption = "&Packages:"
            lbl(5).Visible = True
            btnOpt(0).Visible = False
            btnOpt(1).Visible = False
            lstCon.clear
            lstCon.AddItem lbl(1).Caption
            lstCon.ItemData(lstCon.NewIndex) = lbl(1).Tag
            cmbRpt.clear
            cmbRpt.AddItem "Air List"
            cmbRpt.AddItem "Hotel List"
            cmbRpt.AddItem "Pax List"
            cmbRpt.ListIndex = 2
            txtSQL$ = "SELECT DISTINCT package_detail_supplier.supplier_id, supplier.name"
            txtSQL$ = txtSQL$ & " FROM package_detail_supplier INNER JOIN supplier ON"
            txtSQL$ = txtSQL$ & " package_detail_supplier.supplier_id = supplier.supplier_id"
            txtSQL$ = txtSQL$ & " WHERE package_detail_supplier.package_id = " & lbl(1).Tag & ""
            Call LoadBox(lstSup, txtSQL, 0)
            For i = 0 To lstSup.ListCount - 1
                lstSup.Selected(i) = False
            Next i
        ElseIf lbl(0).Tag = 2 Then 'tour series
        
        '****THIS OPTION HAS BEEN REMOVED****'
        
            mnu(1).enabled = False
            fra.Caption = "&Tour Packages:"
            'DTPick(0).Value = frmTour.cboTime(0).Text
            'DTPick(1).Value = frmTour.cboTime(1).Text
            lstCon.clear
            txtSQL$ = "SELECT DISTINCT package_id, pckg_description FROM tour_view WHERE tour_id = " & frmTour.cboTour.ItemData(frmTour.cboTour.ListIndex) & " AND package_id > 0"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                RECSET(0).MoveFirst
                i = 1
                Do Until RECSET(0).EOF
                    lstCon.AddItem Format(RECSET(0)("package_id")) & " - " & Format(RECSET(0)("pckg_description"))
                    lstCon.ItemData(lstCon.NewIndex) = RECSET(0)("package_id")
                    i = i + 1
                    RECSET(0).MoveNext
                Loop
             End If
             '////////////
             'build package_id string
             flag = False
             sPack = ""
             sPack = "("
             For i = 0 To lstCon.ListCount - 1
                If lstCon.ItemData(i) > 0 Then
                    flag = True
                    sPack = sPack & lstCon.ItemData(i) & ","
                End If
             Next i
             If flag = True Then
                sPack = mId(sPack, 1, Len(sPack) - 1) & ")"
             Else
                sPack = ""
             End If
             txtSQL$ = "SELECT DISTINCT package_detail_supplier.supplier_id, supplier.name"
             txtSQL$ = txtSQL$ & " FROM tour INNER JOIN package_detail_supplier ON"
             txtSQL$ = txtSQL$ & " tour.package_id = package_detail_supplier.package_id"
             txtSQL$ = txtSQL$ & " INNER JOIN supplier ON"
             txtSQL$ = txtSQL$ & " package_detail_supplier.supplier_id = supplier.supplier_id"
             txtSQL$ = txtSQL$ & " WHERE tour.tour_id =" & frmTour.cboTour.ItemData(frmTour.cboTour.ListIndex) & ""
             txtSQL$ = txtSQL$ & " AND package_detail_supplier.package_id IN  " & sPack & ""
             Call LoadBox(lstSup, txtSQL, 0)
             For i = 0 To lstSup.ListCount - 1
                lstSup.Selected(i) = True
             Next i
            lbl(5).Visible = False
            btnOpt(0).Visible = True
            btnOpt(1).Visible = True
            cmbRpt.clear
            cmbRpt.AddItem "Air List"
            cmbRpt.AddItem "Hotel List"
            cmbRpt.AddItem "Pax List"
            cmbRpt.ListIndex = 2
        End If
        txtSQL = "SELECT id, description FROM lookup WHERE type = 'MARKETING CODE' AND id > 0 ORDER BY id"
        Call LoadBox_wText(cmbMrkt, txtSQL, 0, vALL)
  
        Loading = False
    End If
    
End Sub

Private Sub Form_Load()
Dim txtSQL$

    Loading = True
    
    txtSQL$ = "SELECT 0 AS id, 'Package' AS description UNION SELECT id, description FROM lookup"
    txtSQL$ = txtSQL$ & " WHERE type='CONTRACT TYPE' AND id NOT IN (0, 3, 6, 9, 11) ORDER BY id"
    Call LoadBox_wText(cmbType, txtSQL$, 0, vALL)
    cmbType.ListIndex = 8
    
    DTPick(0).Value = Now
    DTPick(1).Value = Now
    
End Sub

Private Sub optmnu_Click(Index As Integer)
Dim txtSQL$, searchStr$
Dim i   As Integer

    Select Case Index
    Case 0:     'Add report item
        LoadVBForm frmAddLay2
        gCHANGEITEM = False
        frmAddLay2.Show vbModal
        If gCHANGEITEM = True Then
            frmAddLay2.grdCnt.col = 2
            lstCon.AddItem frmAddLay2.grdCnt.Text
            lstCon.ItemData(lstCon.NewIndex) = frmAddLay2.grdCnt.RowData(frmAddLay2.grdCnt.row)
            lstCon.Tag = frmAddLay2.grdCnt.RowData(frmAddLay2.grdCnt.row)
            Unload frmAddLay2
            Set frmAddLay2 = Nothing
            '/////////////////iv'populate lstSup
            If lbl(0).Tag = 0 Then 'for contract
                txtSQL$ = "SELECT DISTINCT contract_detail.supplier_id, supplier.name"
                 txtSQL$ = txtSQL$ & " FROM contract_detail INNER JOIN supplier ON"
                txtSQL$ = txtSQL$ & " contract_detail.supplier_id = supplier.supplier_id"
                txtSQL$ = txtSQL$ & " WHERE contract_detail.contract_id = " & lstCon.Tag & ""
                Call LoadBox(lstSup, txtSQL, 0)
                For i = 0 To lstSup.ListCount - 1
                    lstSup.Selected(i) = True
                Next i
            ElseIf lbl(0).Tag = 1 Then 'for packages
               
            ElseIf lbl(0).Tag = 2 Then ' for tour series
            End If
            '////////////////
        End If
    
    Case 1:     'Remove report item
        If lstCon.ListIndex < 0 Then Exit Sub
        If lstCon.ListCount = 1 Then
            lstCon.clear
        Else
            lstCon.RemoveItem (lstCon.ListIndex)
            lstCon.ListIndex = 0
        End If
    
    Case 2:     'Dash
    
    Case 3: 'add supplier
         gCHANGE = False
        LoadVBForm frmFindRefSel
        frmFindRefSel.Tag = Me.Tag
        frmFindRefSel!optRef(0).enabled = False
        frmFindRefSel!optRef(1).Value = True
        frmFindRefSel.Show vbModal
        If gCHANGE Then
            If frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.row) > 0 Then
                frmFindRefSel.grdRef.col = 1
                If InStr(frmFindRefSel.grdRef.Text, ",") > 0 Then
                    lstSup.AddItem Left$(frmFindRefSel.grdRef.Text, InStr(frmFindRefSel.grdRef.Text, ",") - 1)
                    lstSup.ItemData(lstSup.NewIndex) = frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.row)
                Else
                    lstSup.AddItem frmFindRefSel.grdRef.Text
                    lstSup.ItemData(lstSup.NewIndex) = frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.row)
                End If
                flemnu(0).enabled = True
                btnsel(0).enabled = True
            End If
            Unload frmFindRefSel
            Set frmFindRefSel = Nothing
'            txtSQL$ = "SELECT contract.city_id as con_city, supplier.city_id AS sup_city FROM contract, supplier WHERE contract_id = " & Me.Tag & " AND supplier_id = " & lstSup.ItemData(lstSup.NewIndex)
'            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
'                If RECSET(0)("con_city") <> RECSET(0)("sup_city") Then
'                    Call MsgBox("Supplier's city does not match the city for the contract.", vbExclamation, getapptitle)
'                End If
'            End If
        End If

    Case 4: ' remove supplier
        If lstSup.ListIndex < 0 Then Exit Sub
                
        lstSup.RemoveItem lstSup.ListIndex
        
        flemnu(0).enabled = True
        btnsel(0).enabled = True
    
    Case 5:     'Dash
    
    Case 6:     'Export
        Call ExportInsurance
        
    End Select
    
End Sub

