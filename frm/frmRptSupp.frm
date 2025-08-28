VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmRptSupp 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Supplier Activity Report"
   ClientHeight    =   4785
   ClientLeft      =   2010
   ClientTop       =   855
   ClientWidth     =   5700
   Icon            =   "frmRptSupp.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4785
   ScaleWidth      =   5700
   ShowInTaskbar   =   0   'False
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   0
      ScaleHeight     =   615
      ScaleWidth      =   5700
      TabIndex        =   24
      Top             =   4170
      Width           =   5700
      Begin MSComDlg.CommonDialog CMD1 
         Left            =   720
         Top             =   120
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "&Print"
         Height          =   375
         Index           =   1
         Left            =   3240
         TabIndex        =   22
         Top             =   120
         Width           =   1095
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "Cancel"
         Height          =   375
         Index           =   3
         Left            =   4440
         TabIndex        =   23
         Top             =   120
         Width           =   1095
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "&View"
         Height          =   375
         Index           =   0
         Left            =   2040
         TabIndex        =   21
         Top             =   120
         Width           =   1095
      End
   End
   Begin VB.Frame Fra 
      Caption         =   "Date Range:"
      Height          =   1935
      Index           =   1
      Left            =   3240
      TabIndex        =   7
      Top             =   120
      Width           =   2295
      Begin VB.CheckBox chkOver 
         Caption         =   "Show Services for Overlapping Dates"
         Height          =   375
         Left            =   240
         TabIndex        =   12
         Top             =   1440
         Width           =   1695
      End
      Begin MSComCtl2.DTPicker DTPick 
         Height          =   285
         Index           =   0
         Left            =   600
         TabIndex        =   9
         Top             =   480
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "dd MMM yy"
         Format          =   51773443
         CurrentDate     =   36880
      End
      Begin MSComCtl2.DTPicker DTPick 
         Height          =   285
         Index           =   1
         Left            =   600
         TabIndex        =   11
         Top             =   960
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "dd MMM yy"
         Format          =   51773443
         CurrentDate     =   36880
      End
      Begin VB.Label lbl 
         Alignment       =   2  'Center
         Caption         =   "&To:"
         Height          =   255
         Index           =   4
         Left            =   120
         TabIndex        =   10
         Top             =   960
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
   Begin VB.ComboBox cmbMrkt 
      Height          =   315
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   16
      Top             =   2520
      Width           =   4095
   End
   Begin VB.Frame Frame3 
      Caption         =   "Reservation Status"
      Height          =   1335
      Left            =   120
      TabIndex        =   2
      Top             =   720
      Width           =   3015
      Begin VB.CheckBox chkStatus 
         Caption         =   "Cancelled Option"
         Height          =   375
         Index           =   5
         Left            =   1800
         TabIndex        =   26
         Tag             =   "'XU'"
         Top             =   780
         Width           =   1095
      End
      Begin VB.CheckBox chkStatus 
         Caption         =   "Option"
         Height          =   255
         Index           =   4
         Left            =   360
         TabIndex        =   25
         Tag             =   "'U'"
         Top             =   840
         Value           =   1  'Checked
         Width           =   975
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
         Width           =   1215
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
         Caption         =   "Confirmed"
         Height          =   195
         Index           =   3
         Left            =   1680
         TabIndex        =   5
         Tag             =   "'Q'"
         Top             =   240
         Value           =   1  'Checked
         Width           =   1215
      End
   End
   Begin VB.Frame Fra 
      Caption         =   "Suppliers"
      Height          =   1215
      Index           =   0
      Left            =   0
      TabIndex        =   17
      Top             =   2880
      Width           =   5535
      Begin VB.CommandButton btnopt 
         Caption         =   "Re&move"
         Height          =   255
         Index           =   1
         Left            =   4320
         TabIndex        =   20
         Top             =   720
         Width           =   975
      End
      Begin VB.CommandButton btnopt 
         Caption         =   "&Add"
         Height          =   255
         Index           =   0
         Left            =   4320
         TabIndex        =   19
         Top             =   360
         Width           =   975
      End
      Begin VB.ListBox lstSup 
         Height          =   840
         Left            =   120
         TabIndex        =   18
         Top             =   240
         Width           =   4095
      End
   End
   Begin VB.ComboBox cmbType 
      Height          =   315
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   14
      Top             =   2160
      Width           =   4095
   End
   Begin VB.ComboBox cmbRpt 
      Height          =   315
      Left            =   120
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   360
      Width           =   3015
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
      Top             =   2520
      Width           =   975
   End
   Begin VB.Label lbl 
      Caption         =   "Service &Type"
      Height          =   255
      Index           =   5
      Left            =   120
      TabIndex        =   13
      Top             =   2160
      Width           =   1095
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
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&View Report"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Print Report"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Cancel"
         Index           =   3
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
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu optmnu 
         Caption         =   "E&xport Insurance List"
         Index           =   3
      End
   End
End
Attribute VB_Name = "frmRptSupp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading     As Boolean

Private Sub btnopt_Click(Index As Integer)
    Call optmnu_Click(Index)
End Sub
Private Sub btnsel_Click(Index As Integer)
    flemnu_Click (Index)
End Sub

Private Sub Check2_Click()

End Sub

Private Sub cmbRpt_Click()
    Select Case cmbRpt.ListIndex
    Case 0, 3:
        cmbType.enabled = False
    Case Else
        cmbType.enabled = True
    End Select
End Sub
Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$
Dim stDate As String
Dim EDate As String
Dim head_aline As String
Dim orig As String
Dim Dest As String
Dim fno As String
Dim frmTxt$, txtSupp$
Dim status As String
Dim flag As Boolean
Dim iMrkt As Integer
Dim frmGrpTxt$
Dim sort() As String
Dim subfrmTxt() As String
Dim param() As String
Dim rptTitle As String
Dim rptName As String
Dim i As Integer
Dim m   As VbMsgBoxResult
Dim cib As New clsInputBox

    Select Case Index
    Case 0, 1:    'run report
        If lstSup.ListCount < 1 Then Exit Sub
        For i = 0 To 1
            If Not IsDate(dtPick(i).Value) Then
                Call MsgBox("Please enter valid Dates.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        Next i
        frmTxt$ = ""
        txtSupp$ = ""
        dtPick(1).Value = Format(DateAdd("d", 1, dtPick(1).Value), gDateFmt)
        
        'convert date formats to crystal rpts date format
        stDate = "Date(" & Year(dtPick(0).Value) & ", " & Month(dtPick(0).Value) & ", " & day(dtPick(0).Value) & ")"
        EDate = "Date(" & Year(dtPick(1).Value) & ", " & Month(dtPick(1).Value) & ", " & day(dtPick(1).Value) & ")"
        dtPick(1).Value = Format(DateAdd("d", -1, dtPick(1).Value), gDateFmt)

        flag = 0
        For i = 0 To 5
            If chkStatus(i).Value = 1 Then
                If flag = 0 Then
                    status = chkStatus(i).Tag
                    flag = 1
                Else
                    status = status & ", " & chkStatus(i).Tag
                End If
            End If
        Next
        If flag = 0 Then
            Call MsgBox("At least one status field must be checked.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        head_aline = ""
        For i = 0 To lstSup.ListCount - 1
            If i = 0 Then
                txtSupp$ = lstSup.ItemData(i)
                head_aline = head_aline & lstSup.List(i) & "/"
            Else
                txtSupp$ = txtSupp$ & ", " & lstSup.ItemData(i)
                head_aline = head_aline & lstSup.List(i) & "/"
            End If
        Next i
        If head_aline <> "" Then
            head_aline = mId(head_aline, 1, Len(head_aline) - 1)
        End If
        'get market code
        If cmbMrkt.Text <> vALL Then
            iMrkt = cmbMrkt.ItemData(cmbMrkt.ListIndex)
        Else
            iMrkt = 0
        End If

        Select Case cmbRpt.ListIndex
        Case 0:     'air list
            If MsgBox("Would you like to choose the city pairs?", vbYesNo, "City Pairs") = vbYes Then
                With cib
                    .BoxCaption = "Originating Airport"
                    .BoxPromptText = "Enter the Originating Airport Code (max 3 characters):"
                    .BoxDataType = ibxText
                    .ShowDataTypeDescription = False
                    .UseTextLengthRange = True
                    .TextLengthMax = 3
                    .TextLengthMin = 0
                    .InputBoxValue "", orig, m
                End With
                If m = vbCancel Then Exit Sub
                With cib
                    .BoxCaption = "Destination Airport"
                    .BoxPromptText = "Enter the Destination Airport Code (max 3 characters):"
                    .BoxDataType = ibxText
                    .ShowDataTypeDescription = False
                    .UseTextLengthRange = True
                    .TextLengthMax = 3
                    .TextLengthMin = 0
                    .InputBoxValue "", Dest, m
                End With
                If m = vbCancel Then Exit Sub
            Else
                orig = ""
                Dest = ""
            End If
            
            If MsgBox("Would you like to enter a specific flight number?", vbYesNo, "Flight Number") = vbYes Then
                With cib
                    .Initialise
                    .BoxCaption = "Flight Number"
                    .BoxPromptText = "Enter the Flight Number."
                    .BoxDataType = ibxText
                    .InputBoxValue "", fno, m
                End With
                If m = vbCancel Then Exit Sub
            Else
                fno = ""
            End If
            
            frmTxt$ = "{trip_air.departure_date} >= " & stDate & " AND {trip_air.departure_date} < " & EDate & ""
            frmTxt$ = frmTxt$ & " AND {trip_air.supplier_id} in [" & txtSupp$ & "]"
            frmTxt$ = frmTxt$ & " AND {trip_header.status1} in [" & status & "]"
            If iMrkt > 0 Then
                frmTxt$ = frmTxt$ & " AND {trip_header.market_code} in [" & iMrkt & "]"
            End If
            If Len(Trim$(orig)) > 0 Then
                frmTxt$ = frmTxt$ & " AND {airport.air_code} = '" & orig & "'"
            End If
            If Len(Trim$(Dest)) > 0 Then
                frmTxt$ = frmTxt$ & " AND {airport1.air_code} = '" & Dest & "'"
            End If
            If Len(Trim$(fno)) > 0 Then
                frmTxt$ = frmTxt$ & " AND {trip_air.flight_no} = " & Val(fno) & ""
            End If
            
            ReDim param(8)
            param(1) = Format(dtPick(0).Value, gDateFmt)
            param(2) = Format(dtPick(1).Value, gDateFmt)
            param(3) = head_aline
            param(4) = status
            param(5) = orig
            param(6) = Dest
            param(7) = fno
            param(8) = Trim$(cmbMrkt.Text)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
            rptTitle = "Supplier Activity Report - Air Passenger List"
            rptName = gRPTDIR & "supplier_air_list_NEW.rpt"
        
        Case 1:     'hotel list
            If chkOver.Value = checked Then
                frmTxt$ = "(({fit_trip_supplier_view.detail_date} >= " & stDate & " AND {fit_trip_supplier_view.detail_date} < " & EDate & ") OR (({fit_trip_supplier_view.end_date} + 1) >= " & stDate & " AND ({fit_trip_supplier_view.end_date} + 1) < " & EDate & "))"
            Else
                frmTxt$ = "{fit_trip_supplier_view.detail_date} >= " & stDate & " AND {fit_trip_supplier_view.detail_date} <= Date(" & Year(DateAdd("d", 1, dtPick(1).Value)) & ", " & Month(DateAdd("d", 1, dtPick(1).Value)) & ", " & day(DateAdd("d", 1, dtPick(1).Value)) & ")"
            End If
            frmTxt$ = frmTxt$ & " AND {fit_trip_supplier_view.supplier_id} in [" & txtSupp$ & "]"
            If cmbType.Text <> vALL Then
                frmTxt$ = frmTxt$ & " AND {fit_trip_supplier_view.supplier_type} =" & cmbType.ItemData(cmbType.ListIndex) & ""
            End If
            
            If iMrkt > 0 Then
                frmTxt$ = frmTxt$ & " AND {trip_header_view.market_code} in [" & iMrkt & "]"
            End If
            
            frmTxt$ = frmTxt$ & " AND {trip_header_view.status1} in [" & status & "]"
            ReDim param(6)
            param(1) = Format(dtPick(0).Value, gDateFmt)
            param(2) = Format(dtPick(1).Value, gDateFmt)
            param(3) = status
            param(4) = head_aline
            param(5) = Trim$(cmbMrkt.Text)
            param(6) = "Hotel"
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
            rptTitle = "Supplier Activiy Report - Hotel List"
            rptName = gRPTDIR & "supplier_act_hotel.rpt"
            
        Case 2:     'Pax List
            stDate = "Date(" & Year(dtPick(0).Value) & ", " & Month(dtPick(0).Value) & ", " & day(dtPick(0).Value) & ")"
            EDate = "Date(" & Year(dtPick(1).Value) & ", " & Month(dtPick(1).Value) & ", " & day(dtPick(1).Value) & ")"
            
            If chkOver.Value = checked Then
                frmTxt$ = "(({fit_room_item_view.detail_date} >= " & stDate & " AND {fit_room_item_view.detail_date} < " & EDate & ") OR ({fit_room_item_view.end_date} >= " & stDate & " AND {fit_room_item_view.end_date} < " & EDate & "))"
            Else
                frmTxt$ = "{fit_room_item_view.detail_date} >= " & stDate & " AND {fit_room_item_view.detail_date} < Date(" & Year(DateAdd("d", 1, dtPick(1).Value)) & ", " & Month(DateAdd("d", 1, dtPick(1).Value)) & ", " & day(DateAdd("d", 1, dtPick(1).Value)) & ")"
            End If
            frmTxt$ = frmTxt$ & " AND {fit_room_item_view.supplier_id} in [" & txtSupp$ & "]"
            frmTxt$ = frmTxt$ & " AND {trip_header_view.status1} in [" & status & "]"
                        
            If cmbType.Text <> vALL Then
                frmTxt$ = frmTxt$ & " AND {fit_room_item_view.supplier_code} =" & cmbType.ItemData(cmbType.ListIndex) & ""
            End If
            If iMrkt > 0 Then
                frmTxt$ = frmTxt$ & " AND {trip_header_view.market_code} in [" & iMrkt & "]"
            End If
            ReDim param(6)
            param(1) = Format(dtPick(0).Value, gDateFmt)
            param(2) = Format(dtPick(1).Value, gDateFmt)
            param(3) = head_aline
            param(4) = status
            param(5) = Trim$(cmbType.Text)
            param(6) = Trim$(cmbMrkt.Text)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
            rptTitle = "Supplier Activity Report - Pax List"
            rptName = gRPTDIR & "supplier_pax_list1.rpt"
            
        Case 3:     'Insurance List
            frmTxt$ = "{trip_header.option_date} >= " & stDate & " AND {trip_header.option_date} <= " & EDate
            frmTxt$ = frmTxt$ & " AND {fit_trip_detail_supplier.supplier_id} in [" & txtSupp$ & "]"
            
            If iMrkt > 0 Then
                frmTxt$ = frmTxt$ & " AND {trip_header.market_code} in [" & iMrkt & "]"
            End If
            
            frmTxt$ = frmTxt$ & " AND {trip_header.status1} in [" & status & "]"
            ReDim param(8)
            param(1) = Format(dtPick(0).Value, gDateFmt)
            param(2) = Format(dtPick(1).Value, gDateFmt)
            param(3) = status
            param(4) = head_aline
            param(5) = Trim$(cmbMrkt.Text)
            param(6) = ""
            param(7) = ""
            param(8) = ""
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
            rptTitle = "Insurance Report"
            rptName = gRPTDIR & "supplier_insurance.rpt"
        End Select
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    Case 3:     'Cancel
        Unload Me
        
    End Select
    
End Sub

Private Sub Form_Load()
Dim txtSQL$

    Loading = True
    
    cmbRpt.AddItem "Air List"
    cmbRpt.AddItem "Hotel List"
    cmbRpt.AddItem "Pax List"
    'cmbRpt.AddItem "Insurance List"
    cmbRpt.ListIndex = 2
    
    txtSQL$ = "SELECT id,description FROM lookup"
    txtSQL$ = txtSQL$ & " WHERE type='CONTRACT TYPE'"
    txtSQL$ = txtSQL$ & " AND id NOT IN (0, 3, 6, 9, 11) ORDER BY description"
    Call LoadBox_wText(cmbType, txtSQL$, 0, vALL)
    
    txtSQL = "SELECT id, description FROM lookup WHERE type = 'MARKETING CODE' AND id > 0 ORDER BY id"
    Call LoadBox_wText(cmbMrkt, txtSQL, 0, vALL)
    chkOver.Value = vbUnchecked 'Set it unchecked by default..as per Leah request 12 Jun 20003
    dtPick(0).Value = Format(Now, gDateFmt)
    dtPick(1).Value = Format(Now, gDateFmt)
    
End Sub
Private Sub lstSup_MouseDown(Button As Integer, Shift As Integer, X As Single, y As Single)
    If Button = vbRightButton Then
        PopupMenu mnu(1)
    End If
End Sub
Private Sub optmnu_Click(Index As Integer)
Dim txtSQL$, searchStr$

    Select Case Index
    Case 0:     'Add report item
        
        LoadVBForm frmFindRefSel
        gCHANGE = False
        frmFindRefSel.optRef(0).enabled = False
        frmFindRefSel.optRef(1).Value = True
        frmFindRefSel.Show vbModal
        If gCHANGE = True Then
            frmFindRefSel.grdRef.col = 1
            lstSup.AddItem frmFindRefSel.grdRef.Text
            lstSup.ItemData(lstSup.NewIndex) = frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.row)
            lstSup.Tag = frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.row)
            Unload frmFindRefSel
            Set frmFindRefSel = Nothing
        End If
    
    Case 1:     'Remove report item
        If lstSup.ListIndex < 0 Then Exit Sub
        If lstSup.ListCount = 1 Then
            lstSup.clear
        Else
            lstSup.RemoveItem (lstSup.ListIndex)
            lstSup.ListIndex = 0
        End If
    
    Case 2:     'Dash
    
    Case 3:     'Export Insurance
        If lstSup.ListCount < 1 Then Exit Sub
        
        Call ExportInsurance
        
    End Select
    
End Sub


Private Sub ExportInsurance()
Dim i As Integer
Dim j As Integer
Dim txtSQL$, inTxt$, stat$, supp$

    CMD1.DialogTitle = "Save As"
    CMD1.InitDir = "C:\"
    CMD1.Filter = "Text Files (*.txt)|*.txt"
    CMD1.ShowSave
    
    If Len(CMD1.Filename) <= 0 Then Exit Sub
    If Right$(CMD1.Filename, 4) <> ".txt" Then
        CMD1.Filename = CMD1.Filename & ".txt"
    End If
    
    txtSQL$ = "SELECT first_name, last_name, fit_trip_detail_supplier.trip_id, option_date, start_date FROM fit_trip_detail_supplier"
    txtSQL$ = txtSQL$ & " INNER JOIN trip_rooms ON (fit_trip_detail_supplier.trip_id = trip_rooms.trip_id AND fit_trip_detail_supplier.detail_date = trip_rooms.room_date AND fit_trip_detail_supplier.room_id = trip_rooms.room_id)"
    txtSQL$ = txtSQL$ & " INNER JOIN pax_list ON (trip_rooms.trip_id = pax_list.trip_id AND trip_rooms.pax_id = pax_list.pax_id)"
    txtSQL$ = txtSQL$ & " INNER JOIN trip_header ON (fit_trip_detail_supplier.trip_id = trip_header.trip_id)"
    txtSQL$ = txtSQL$ & " WHERE trip_header.option_date >= '" & Format(dtPick(0).Value, gDateFmt) & "' AND trip_header.option_date <= '" & Format(dtPick(1).Value, gDateFmt) & "'"
    txtSQL$ = txtSQL$ & " AND supplier_id IN ("
    
    supp$ = ""
    For j = 0 To lstSup.ListCount - 1
        If j = 0 Then
            supp$ = supp$ & lstSup.ItemData(j)
        Else
            supp$ = supp$ & ", " & lstSup.ItemData(j)
        End If
    Next j
    txtSQL$ = txtSQL$ & supp$ & ")"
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
