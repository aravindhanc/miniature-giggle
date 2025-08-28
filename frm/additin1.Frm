VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAddItin1 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Add Itinerary"
   ClientHeight    =   9915
   ClientLeft      =   1695
   ClientTop       =   375
   ClientWidth     =   11100
   ForeColor       =   &H80000008&
   Icon            =   "additin1.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   9915
   ScaleWidth      =   11100
   ShowInTaskbar   =   0   'False
   Begin VB.TextBox txtItem 
      Height          =   315
      Index           =   2
      Left            =   1560
      TabIndex        =   0
      Top             =   120
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      Caption         =   "Searc&h Itinerary"
      Height          =   6135
      Left            =   120
      TabIndex        =   27
      Top             =   3240
      Width           =   10815
      Begin VB.CommandButton btnAdm 
         Caption         =   "&New Itinerary"
         Height          =   375
         Index           =   2
         Left            =   240
         Style           =   1  'Graphical
         TabIndex        =   20
         Top             =   5640
         Width           =   1335
      End
      Begin VB.ComboBox cmb 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1080
         TabIndex        =   18
         Tag             =   "city_id"
         Top             =   1080
         Width           =   4215
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00C00000&
         Height          =   3735
         Index           =   0
         Left            =   240
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   19
         Tag             =   "begin_date"
         Top             =   1800
         Width           =   10455
      End
      Begin VB.ComboBox cmbCity 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1080
         TabIndex        =   17
         Tag             =   "city_id"
         Top             =   720
         Width           =   4215
      End
      Begin VB.ComboBox cmbCnty 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1080
         TabIndex        =   16
         Tag             =   "city_id"
         Top             =   360
         Width           =   4215
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "&Description:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   31
         Tag             =   "1"
         Top             =   1560
         Width           =   975
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "&Itineraries:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   30
         Top             =   1080
         Width           =   855
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "&City:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   2
         Left            =   360
         TabIndex        =   29
         Top             =   720
         Width           =   615
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Cou&ntry:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   4
         Left            =   240
         TabIndex        =   28
         Top             =   360
         Width           =   735
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Dates Available:"
      Height          =   2655
      Left            =   120
      TabIndex        =   24
      Top             =   480
      Width           =   5535
      Begin VB.TextBox txtHrs 
         Height          =   285
         Left            =   960
         MaxLength       =   2
         TabIndex        =   13
         Top             =   2280
         Width           =   375
      End
      Begin VB.TextBox txtMins 
         Height          =   285
         Left            =   1440
         MaxLength       =   2
         TabIndex        =   14
         Top             =   2280
         Width           =   375
      End
      Begin VB.TextBox txtSecs 
         Height          =   285
         Left            =   1920
         MaxLength       =   2
         TabIndex        =   15
         Top             =   2280
         Width           =   375
      End
      Begin VB.CommandButton cmd 
         Caption         =   "Remove"
         Height          =   255
         Index           =   1
         Left            =   4560
         TabIndex        =   11
         Top             =   960
         Width           =   855
      End
      Begin VB.CommandButton cmd 
         Caption         =   "Add"
         Height          =   255
         Index           =   0
         Left            =   4560
         TabIndex        =   10
         Top             =   600
         Width           =   855
      End
      Begin VB.ListBox lstdates 
         Height          =   1230
         Left            =   960
         TabIndex        =   12
         Top             =   960
         Width           =   3480
      End
      Begin VB.CheckBox chkDay 
         Alignment       =   1  'Right Justify
         Caption         =   "Sat"
         Height          =   255
         Index           =   6
         Left            =   4320
         TabIndex        =   7
         Tag             =   "sat_sw"
         Top             =   240
         Value           =   1  'Checked
         Width           =   615
      End
      Begin VB.CheckBox chkDay 
         Alignment       =   1  'Right Justify
         Caption         =   "Fri"
         Height          =   255
         Index           =   5
         Left            =   3720
         TabIndex        =   6
         Tag             =   "fri_sw"
         Top             =   240
         Value           =   1  'Checked
         Width           =   495
      End
      Begin VB.CheckBox chkDay 
         Alignment       =   1  'Right Justify
         Caption         =   "Thu"
         Height          =   255
         Index           =   4
         Left            =   3000
         TabIndex        =   5
         Tag             =   "thu_sw"
         Top             =   240
         Value           =   1  'Checked
         Width           =   615
      End
      Begin VB.CheckBox chkDay 
         Alignment       =   1  'Right Justify
         Caption         =   "Wed"
         Height          =   255
         Index           =   3
         Left            =   2280
         TabIndex        =   4
         Tag             =   "wed_sw"
         Top             =   240
         Value           =   1  'Checked
         Width           =   735
      End
      Begin VB.CheckBox chkDay 
         Alignment       =   1  'Right Justify
         Caption         =   "Tue"
         Height          =   255
         Index           =   2
         Left            =   1560
         TabIndex        =   3
         Tag             =   "tue_sw"
         Top             =   240
         Value           =   1  'Checked
         Width           =   615
      End
      Begin VB.CheckBox chkDay 
         Alignment       =   1  'Right Justify
         Caption         =   "Mon"
         Height          =   255
         Index           =   1
         Left            =   840
         TabIndex        =   2
         Tag             =   "mon_sw"
         Top             =   240
         Value           =   1  'Checked
         Width           =   615
      End
      Begin VB.CheckBox chkDay 
         Alignment       =   1  'Right Justify
         Caption         =   "Sun"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   1
         Tag             =   "sun_sw"
         Top             =   240
         Value           =   1  'Checked
         Width           =   615
      End
      Begin MSComCtl2.DTPicker dtpick 
         Height          =   300
         Index           =   0
         Left            =   960
         TabIndex        =   8
         Tag             =   "begin_date"
         Top             =   600
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   529
         _Version        =   393216
         CustomFormat    =   "dd MMM yyyy"
         Format          =   62324739
         CurrentDate     =   36984
      End
      Begin MSComCtl2.DTPicker dtpick 
         Height          =   300
         Index           =   1
         Left            =   3000
         TabIndex        =   9
         Tag             =   "end_date"
         Top             =   600
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   529
         _Version        =   393216
         CustomFormat    =   "dd MMM yyyy"
         Format          =   62324739
         CurrentDate     =   36984
      End
      Begin VB.Label lbl 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         Caption         =   ":"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   13
         Left            =   1320
         TabIndex        =   36
         Tag             =   "3"
         Top             =   2280
         Width           =   135
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         Caption         =   "(hh:mm:ss) 24 Hrs"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   14
         Left            =   2400
         TabIndex        =   35
         Tag             =   "3"
         Top             =   2295
         Width           =   1455
      End
      Begin VB.Label lbl 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         Caption         =   ":"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   15
         Left            =   1800
         TabIndex        =   34
         Tag             =   "3"
         Top             =   2280
         Width           =   135
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "Time:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   6
         Left            =   240
         TabIndex        =   33
         Tag             =   "1"
         Top             =   2295
         Width           =   615
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "From:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   5
         Left            =   240
         TabIndex        =   25
         Tag             =   "1"
         Top             =   600
         Width           =   615
      End
      Begin VB.Label lbl 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Caption         =   "to"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   10
         Left            =   2520
         TabIndex        =   26
         Tag             =   "1"
         Top             =   600
         Width           =   375
      End
   End
   Begin VB.CommandButton btnAdm 
      Caption         =   "&Save"
      Height          =   375
      Index           =   0
      Left            =   7200
      Style           =   1  'Graphical
      TabIndex        =   21
      Top             =   9480
      Width           =   1095
   End
   Begin VB.CommandButton btnAdm 
      Caption         =   "&Cancel"
      Height          =   375
      Index           =   1
      Left            =   9720
      Style           =   1  'Graphical
      TabIndex        =   22
      Top             =   9480
      Width           =   1095
   End
   Begin VB.ComboBox cmbDay 
      Height          =   315
      Left            =   1560
      Style           =   2  'Dropdown List
      TabIndex        =   32
      Top             =   120
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "&Day of Package:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   3
      Left            =   120
      TabIndex        =   23
      Top             =   120
      Width           =   1335
   End
End
Attribute VB_Name = "frmAddItin1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.

Dim Loading As Integer
Dim Callfrm As Form


Private Sub btnAdm_Click(Index As Integer)
Dim txtSQL$, txtsql1$, rcds&
Dim sDOW            As String
Dim i               As Integer
Dim prevDay         As String
Dim counter         As Integer
Dim itinerary_time  As String

    Select Case Index
    Case 0:  'save
        
        If cmb.ListIndex < 0 Then
            MsgBox "Itinerary Code must be selected.", vbOKOnly, GetAppTitle
            Exit Sub
        End If
        'validate data
        If lbl(0).Tag = "C" Then
            If IsNumeric(txtItem(2).Text) = False Then
                MsgBox "Day number should be numeric", vbOKOnly, GetAppTitle
                txtItem(2).SetFocus
                Exit Sub
            End If
        End If
        
        'Validate date range
        If dtPick(0).Value > dtPick(1).Value Then
            MsgBox "Please check the date range", vbOKOnly, GetAppTitle
            Exit Sub
        End If
        
        'Validate Departure Time
        If Len(txtHrs.Text) <> 2 Then
            Call MsgBox("Dept Time - Hours is invalid.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        If CInt(txtHrs.Text) > 23 Then
            Call MsgBox("Dept Time - Hours is invalid.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        If Len(txtMins.Text) <> 2 Then
            Call MsgBox("Dept Time - Minutes is invalid.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        If CInt(txtMins.Text) > 59 Then
            Call MsgBox("Dept Time - Minutes is invalid.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        If Len(txtSecs.Text) <> 2 Then
            Call MsgBox("Dept Time - Seconds is invalid.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        If CInt(txtSecs.Text) > 59 Then
            Call MsgBox("Dept Time - Seconds is invalid.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        sDOW = get_DOW
        
        itinerary_time = txtHrs.Text + ":" + txtMins.Text + ":" + txtSecs.Text
        
        'pgh 22.02.2006 Check Itinerary doesn't already exist
        If lstdates.ListCount > 0 Then
            counter = lstdates.ListCount - 1
        Else
            counter = 0
        End If
        For i = 0 To counter
            If lbl(0).Tag = "P" Then
                txtSQL$ = "SELECT itinerary_id, detail_day, start_date, end_date, days_of_week FROM package_detail WHERE package_id = " & Me.Tag & " AND detail_day = " & cmbDay.List(cmbDay.ListIndex)
                prevDay = cmbDay.Tag
            Else
                txtSQL$ = "SELECT itinerary_id, detail_day, start_date, end_date, days_of_week FROM contract_detail_itinerary WHERE contract_id = " & Me.Tag & " AND detail_day = " & Trim$(txtItem(2).Text)
                prevDay = txtItem(2).Tag
            End If
            If lstdates.ListCount > 0 Then
                txtSQL$ = txtSQL$ & " AND days_of_week = '" & sDOW & "' AND ((start_date BETWEEN '" & Format(Split(lstdates.List(i), "-")(0), gDateFmt) & "' AND '" & Format(Split(lstdates.List(i), "-")(1), gDateFmt) & "') OR (end_date BETWEEN '" & Format(Split(lstdates.List(i), "-")(0), gDateFmt) & "' AND '" & Format(Split(lstdates.List(i), "-")(1), gDateFmt) & "') OR ('" & Format(Split(lstdates.List(i), "-")(1), gDateFmt) & "' BETWEEN start_date AND end_date))"
            Else
                txtSQL$ = txtSQL$ & " AND days_of_week = '" & sDOW & "' AND ((start_date BETWEEN '" & Format(dtPick(0).Value, gDateFmt) & "' AND '" & Format(dtPick(1).Value, gDateFmt) & "') OR (end_date BETWEEN '" & Format(dtPick(0).Value, gDateFmt) & "' AND '" & Format(dtPick(1).Value, gDateFmt) & "') OR ('" & Format(dtPick(0).Value, gDateFmt) & "' BETWEEN start_date AND end_date))"
            End If
            rcds& = ATTEMPT(0, QUERY, txtSQL, True)
            If rcds& > 0 Then
                If gMODIFY = True Then  'Check that the overlapping itin isn't this one.
                    Do Until RECSET(0).EOF
                        If RECSET(0)("detail_day") <> prevDay Or Format(RECSET(0)("start_date"), gDateFmt) <> dtPick(0).Tag Or Format(RECSET(0)("end_date"), gDateFmt) <> dtPick(1).Tag Or RECSET(0)("days_of_week") <> chkDay(0).Tag Then
                            If MsgBox("Your itinerary dates overlap records in the database.  Are you sure you want to continue?", vbYesNo, GetAppTitle) = vbNo Then
                                Exit Sub
                            End If
                        End If
                        RECSET(0).MoveNext
                    Loop
                Else
                    If MsgBox("Your itinerary dates overlap records in the database.  Are you sure you want to continue?", vbYesNo, GetAppTitle) = vbNo Then
                        Exit Sub
                    End If
                End If
            End If
        Next i
        
        gDB.BeginTrans
        If lbl(0).Tag = "P" Then
            If gMODIFY = False Then 'add
                If lstdates.ListCount <= 0 Then
                    txtSQL$ = "INSERT INTO package_detail(package_id, detail_day, itinerary_id, start_date, end_date, days_of_week, itinerary_time) VALUES"
                    txtSQL$ = txtSQL$ & " (" & Me.Tag & ", " & cmbDay.List(cmbDay.ListIndex) & ", '" & cmb.List(cmb.ListIndex) & "', '" & Format(dtPick(0).Value, gDateFmt) & "', '" & Format(dtPick(1).Value, gDateFmt) & "', '" & sDOW & "', '" & itinerary_time & "')"
                    'Store changes
                    txtSQL$ = txtSQL$ & " ; INSERT INTO dbo.package_pax_itin_changes (package_id, action_code, usr_id, creation_date, detail_day, itinerary_id, start_date, end_date, days_of_week, link_group, itinerary_time)"
                    txtSQL$ = txtSQL$ & " VALUES(" & Me.Tag & ", 'I', '" & FixQuote(gUSRID) & "', getdate(), " & cmbDay.List(cmbDay.ListIndex) & ", '" & cmb.List(cmb.ListIndex) & "', '" & Format(dtPick(0).Value, gDateFmt) & "', '" & Format(dtPick(1).Value, gDateFmt) & "', '" & sDOW & "', 0, '" & itinerary_time & "')"
                    If ATTEMPT(0, TRANSACTION, txtSQL$, True) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                Else
                    For i = 0 To lstdates.ListCount - 1
                        txtSQL$ = "INSERT INTO package_detail(package_id, detail_day, itinerary_id, start_date, end_date, days_of_week, itinerary_time) VALUES"
                        txtSQL$ = txtSQL$ & " (" & Me.Tag & ", " & cmbDay.List(cmbDay.ListIndex) & ", '" & cmb.List(cmb.ListIndex) & "', '" & Split(lstdates.List(i), "-")(0) & "', '" & Split(lstdates.List(i), "-")(1) & "', '" & sDOW & "', '" & itinerary_time & "')"
                        'Record changes
                        txtSQL$ = txtSQL$ & " ; INSERT INTO dbo.package_pax_itin_changes (package_id, action_code, usr_id, creation_date, detail_day, itinerary_id, start_date, end_date, days_of_week, link_group, itinerary_time)"
                        txtSQL$ = txtSQL$ & " VALUES(" & Me.Tag & ", 'I', '" & FixQuote(gUSRID) & "', getdate(), " & cmbDay.List(cmbDay.ListIndex) & ", '" & cmb.List(cmb.ListIndex) & "', '" & Split(lstdates.List(i), "-")(0) & "', '" & Split(lstdates.List(i), "-")(1) & "', '" & sDOW & "', 0, '" & itinerary_time & "')"
                        If ATTEMPT(0, TRANSACTION, txtSQL$, True) < 0 Then
                            gDB.RollbackTrans
                            Exit Sub
                        End If
                    Next i
                End If
                
            Else 'modify
                'Record changes
                txtSQL$ = "INSERT INTO dbo.package_pax_itin_changes (package_id, action_code, usr_id, creation_date, detail_day, itinerary_id, start_date, end_date, days_of_week, link_group, itinerary_time)"
                txtSQL$ = txtSQL$ & " SELECT package_id, 'D', '" & FixQuote(gUSRID) & "', getdate(), detail_day, itinerary_id, start_date, end_date, days_of_week, link_group, itinerary_time "
                txtSQL$ = txtSQL$ & " FROM dbo.package_detail "
                txtSQL$ = txtSQL$ & " WHERE itinerary_id = '" & cmb.Tag & "' AND package_id = " & Me.Tag & " AND detail_day = " & cmbDay.Tag & ""
                txtSQL$ = txtSQL$ & " AND start_date = '" & dtPick(0).Tag & "' AND end_date = '" & dtPick(1).Tag & "'"
                txtSQL$ = txtSQL$ & "; INSERT INTO dbo.package_pax_itin_changes (package_id, action_code, usr_id, creation_date, detail_day, itinerary_id, start_date, end_date, days_of_week, link_group, itinerary_time)"
                txtSQL$ = txtSQL$ & " SELECT package_id, 'I', '" & FixQuote(gUSRID) & "', getdate(), " & cmbDay.List(cmbDay.ListIndex) & ", itinerary_id, '" & Format(dtPick(0).Value, gDateFmt) & "', '" & Format(dtPick(1).Value, gDateFmt) & "', '" & sDOW & "', link_group, '" & itinerary_time & "' "
                txtSQL$ = txtSQL$ & " FROM dbo.package_detail "
                txtSQL$ = txtSQL$ & " WHERE itinerary_id = '" & cmb.Tag & "' AND package_id = " & Me.Tag & " AND detail_day = " & cmbDay.Tag & ""
                txtSQL$ = txtSQL$ & " AND start_date = '" & dtPick(0).Tag & "' AND end_date = '" & dtPick(1).Tag & "'"
                txtSQL$ = txtSQL$ & "; UPDATE dbo.package_detail SET detail_day = " & Trim$(cmbDay.List(cmbDay.ListIndex)) & ","
                txtSQL$ = txtSQL$ & " start_date = '" & Format(dtPick(0).Value, gDateFmt) & "', end_date = '" & Format(dtPick(1).Value, gDateFmt) & "',"
                txtSQL$ = txtSQL$ & " days_of_week = '" & sDOW & "', "
                txtSQL$ = txtSQL$ & " itinerary_time = '" & itinerary_time & "'"
                txtSQL$ = txtSQL$ & " WHERE itinerary_id = '" & cmb.Tag & "' AND package_id = " & Me.Tag & " AND detail_day = " & cmbDay.Tag & ""
                txtSQL$ = txtSQL$ & " AND start_date = '" & dtPick(0).Tag & "' AND end_date = '" & dtPick(1).Tag & "'"
                If ATTEMPT(0, TRANSACTION, txtSQL$, True) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
            End If
        ElseIf lbl(0).Tag = "C" Then
            If gMODIFY = False Then 'add
                If lstdates.ListCount <= 0 Then
                    txtSQL$ = "INSERT INTO contract_detail_itinerary (contract_id, detail_day, itinerary_id, start_date, end_date, days_of_week, itinerary_time) VALUES"
                    txtSQL$ = txtSQL$ & " (" & Me.Tag & ", " & Trim$(txtItem(2).Text) & ", '" & cmb.List(cmb.ListIndex) & "', '" & Format(dtPick(0).Value, gDateFmt) & "', '" & Format(dtPick(1).Value, gDateFmt) & "', '" & sDOW & "', '" & itinerary_time & "')"
                    If ATTEMPT(0, TRANSACTION, txtSQL$, True) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                Else
                    For i = 0 To lstdates.ListCount - 1
                        txtSQL$ = "INSERT INTO contract_detail_itinerary (contract_id, detail_day, itinerary_id, start_date, end_date, days_of_week, itinerary_time) VALUES"
                        txtSQL$ = txtSQL$ & " (" & Me.Tag & ", " & Trim$(txtItem(2).Text) & ", '" & cmb.List(cmb.ListIndex) & "', '" & Split(lstdates.List(i), "-")(0) & "', '" & Split(lstdates.List(i), "-")(1) & "', '" & sDOW & "', '" & itinerary_time & "')"
                    Next i
                    If ATTEMPT(0, TRANSACTION, txtSQL$, True) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                End If
            Else 'modify
                txtSQL$ = "UPDATE contract_detail_itinerary SET detail_day = " & Trim$(txtItem(2).Text) & ","
                txtSQL$ = txtSQL$ & " start_date = '" & Format(dtPick(0).Value, gDateFmt) & "', end_date = '" & Format(dtPick(1).Value, gDateFmt) & "',"
                txtSQL$ = txtSQL$ & " days_of_week = '" & sDOW & "', "
                txtSQL$ = txtSQL$ & " itinerary_time = '" & itinerary_time & "'"
                txtSQL$ = txtSQL$ & " WHERE itinerary_id = '" & cmb.Tag & "' AND contract_id = " & Me.Tag & " AND detail_day = " & txtItem(2).Tag & ""
                txtSQL$ = txtSQL$ & " AND start_date = '" & dtPick(0).Tag & "' AND end_date = '" & dtPick(1).Tag & "'"
                If ATTEMPT(0, TRANSACTION, txtSQL$, True) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
            End If
        End If
        gDB.CommitTrans
        
        gCHANGE = True
        Me.Hide

    Case 1:   'cancel
        Unload Me
  
    Case 2: 'New
        LoadVBForm frmItin
        frmItin.Tag = "YYY"
        frmItin.txtCallingProgram = "PACKAGE"

        frmItin.Show vbModal
            
        If frmItin.txtItinerary.Text <> "" Then
            cmbCnty.clear
            cmbCity.clear
            txtItem(0).Text = ""
            
            txtSQL$ = "SELECT country_id, country_name, city_id, city_name, description FROM dbo.itinerary_view WHERE trip_id = 0 AND status = 1 AND itinerary_id = '" & frmItin.txtItinerary.Text & "'"
            If ATTEMPT(4, QUERY, txtSQL$, True) > 0 Then
                If Not vb6IsNull(RECSET(4)("country_id")) And RECSET(4)("country_id") <> 0 Then
                    cmbCnty.AddItem RECSET(4)("country_name")
                    cmbCnty.ItemData(cmbCnty.NewIndex) = RECSET(4)("country_id")
                    cmbCnty.ListIndex = cmbCnty.NewIndex
                End If
                If Not vb6IsNull(RECSET(4)("city_id")) And RECSET(4)("city_id") <> 0 Then
                    cmbCity.AddItem RECSET(4)("city_name")
                    cmbCity.ItemData(cmbCity.NewIndex) = RECSET(4)("city_id")
                    cmbCity.ListIndex = cmbCity.NewIndex
                End If
                cmb.AddItem frmItin.txtItinerary.Text
                cmb.ItemData(cmb.NewIndex) = 0
                cmb.ListIndex = cmb.NewIndex

                If Not vb6IsNull(RECSET(4)("description")) Then
                    txtItem(0).Text = RECSET(4)("description").Value
                End If
                 btnAdm(0).enabled = True
            End If
        
        
        End If
        
        Unload frmItin
        
    End Select

End Sub

Private Sub chkDay_Click(Index As Integer)
    btnAdm(0).enabled = True
End Sub

Private Sub cmb_Click()
Dim txtSQL$
    
    If cmb.ListIndex >= 0 Then
        txtSQL$ = "SELECT description FROM dbo.itinerary_header WHERE itinerary_id = '" & cmb.List(cmb.ListIndex) & "' AND trip_id = 0 and status = 1"
        If ATTEMPT(4, QUERY, txtSQL$, True) > 0 Then
            If Not vb6IsNull(RECSET(4).fields("description")) Then
                txtItem(0).Text = RECSET(4).fields("description").Value
            End If
        End If
    End If

    btnAdm(0).enabled = True

'Dim criteria As String
'Dim txtSQL$
'If loading = False Then
'    'initialize text to blank
'    txtItem(0).Text = ""
'
'    ReDim desRECSET(0)
'    txtSQL$ = "SELECT description FROM itinerary_view WHERE itinerary_id = '" & cmb.List(cmb.ListIndex) & "' AND trip_id = 0"
'    If ATTEMPT(4, QUERY, txtSQL$, True) > 0 Then     'get value, then reset new value
'        If Not vb6IsNull(RECSET(4).Fields("description")) Then
'            txtItem(0).Text = RECSET(4).Fields("description").Value
'        End If
'    End If
'
'    btnAdm(0).enabled = True
'End If
End Sub


Private Sub cmb_KeyPress(KeyAscii As Integer)
Dim txtSQL$

    If KeyAscii = 13 Then

        If cmb.ListIndex >= 0 Then
            txtItem(0).Text = ""
            Exit Sub
        End If
    
        If Len(Trim$(cmb.Text)) <= 0 Then
            txtItem(0).Text = ""
            Exit Sub
        End If
        
        txtItem(0).Text = ""
        
        If cmbCnty.ListIndex >= 0 And cmbCity.ListIndex >= 0 Then
            txtSQL$ = "SELECT 0, itinerary_id FROM dbo.itinerary_view WHERE trip_id = 0 AND status = 1 AND country_id = " & cmbCnty.ItemData(cmbCnty.ListIndex) & " AND city_id = " & cmbCity.ItemData(cmbCity.ListIndex) & " AND itinerary_id like '" & Trim(FixQuote(cmb.Text)) & "%' ORDER BY itinerary_id"
        ElseIf cmbCnty.ListIndex >= 0 Then
            txtSQL$ = "SELECT 0, itinerary_id FROM dbo.itinerary_view WHERE trip_id = 0 AND status = 1 AND country_id = " & cmbCnty.ItemData(cmbCnty.ListIndex) & " AND itinerary_id like '" & Trim(FixQuote(cmb.Text)) & "%' ORDER BY itinerary_id"
        ElseIf cmbCity.ListIndex >= 0 Then
            txtSQL$ = "SELECT 0, itinerary_id FROM dbo.itinerary_view WHERE trip_id = 0 AND status = 1 AND city_id = " & cmbCity.ItemData(cmbCity.ListIndex) & " AND itinerary_id like '" & Trim(FixQuote(cmb.Text)) & "%' ORDER BY itinerary_id"
        Else
            txtSQL$ = "SELECT 0, itinerary_id FROM dbo.itinerary_view WHERE trip_id = 0 AND status = 1 AND itinerary_id like '" & Trim(FixQuote(cmb.Text)) & "%' ORDER BY itinerary_id"
        End If
        Call LoadBox(cmb, txtSQL$, 0)
        
        If cmb.ListIndex >= 0 Then
            txtSQL$ = "SELECT description FROM dbo.itinerary_header WHERE itinerary_id = '" & cmb.List(cmb.ListIndex) & "' AND trip_id = 0 and status = 1"
            If ATTEMPT(4, QUERY, txtSQL$, True) > 0 Then
                If Not vb6IsNull(RECSET(4).fields("description")) Then
                    txtItem(0).Text = RECSET(4).fields("description").Value
                End If
            End If
        End If
        
        btnAdm(0).enabled = True
    End If
End Sub

Private Sub cmb_LostFocus()
Dim txtSQL$

    If cmb.ListIndex >= 0 Then
        txtItem(0).Text = ""
        Exit Sub
    End If

    If Len(Trim$(cmb.Text)) <= 0 Then
        txtItem(0).Text = ""
        Exit Sub
    End If
    
    txtItem(0).Text = ""
    
    If cmbCnty.ListIndex >= 0 And cmbCity.ListIndex >= 0 Then
        txtSQL$ = "SELECT 0, itinerary_id FROM dbo.itinerary_view WHERE trip_id = 0 AND status = 1 AND country_id = " & cmbCnty.ItemData(cmbCnty.ListIndex) & " AND city_id = " & cmbCity.ItemData(cmbCity.ListIndex) & " AND itinerary_id like '" & Trim(FixQuote(cmb.Text)) & "%' ORDER BY itinerary_id"
    ElseIf cmbCnty.ListIndex >= 0 Then
        txtSQL$ = "SELECT 0, itinerary_id FROM dbo.itinerary_view WHERE trip_id = 0 AND status = 1 AND country_id = " & cmbCnty.ItemData(cmbCnty.ListIndex) & " AND itinerary_id like '" & Trim(FixQuote(cmb.Text)) & "%' ORDER BY itinerary_id"
    ElseIf cmbCity.ListIndex >= 0 Then
        txtSQL$ = "SELECT 0, itinerary_id FROM dbo.itinerary_view WHERE trip_id = 0 AND status = 1 AND city_id = " & cmbCity.ItemData(cmbCity.ListIndex) & " AND itinerary_id like '" & Trim(FixQuote(cmb.Text)) & "%' ORDER BY itinerary_id"
    Else
        txtSQL$ = "SELECT 0, itinerary_id FROM dbo.itinerary_view WHERE trip_id = 0 AND status = 1 AND itinerary_id like '" & Trim(FixQuote(cmb.Text)) & "%' ORDER BY itinerary_id"
    End If
    Call LoadBox(cmb, txtSQL$, 0)
    
    If cmb.ListIndex >= 0 Then
        txtSQL$ = "SELECT description FROM dbo.itinerary_header WHERE itinerary_id = '" & cmb.List(cmb.ListIndex) & "' AND trip_id = 0 and status = 1"
        If ATTEMPT(4, QUERY, txtSQL$, True) > 0 Then
            If Not vb6IsNull(RECSET(4).fields("description")) Then
                txtItem(0).Text = RECSET(4).fields("description").Value
            End If
        End If
    End If
    
    btnAdm(0).enabled = True
    
End Sub

Private Sub cmbCity_Click()
'Dim txtSQL$
'    If gMODIFY = False Then
'        If loading = False Then
'            If cmbCity.ListIndex > -1 Then
'                'load itinerary boxes
'                cmb.clear
'                txtItem(0).Text = ""
'                If cmbCity.ListIndex > 0 Then
'                    txtSQL$ = "SELECT 0, itinerary_id FROM itinerary_header WHERE city_id = " & cmbCity.ItemData(cmbCity.ListIndex) & " AND trip_id = 0 and status = 1 ORDER BY itinerary_id"
'                ElseIf cmbCity.ListIndex = 0 Then
'                    txtSQL$ = "SELECT 0, itinerary_id FROM itinerary_header WHERE city_id = " & cmbCity.ItemData(cmbCity.ListIndex) & " AND trip_id = 0 and status = 1 ORDER BY itinerary_id"
'                End If
'                Call LoadBox(cmb, txtSQL$, 0)
'            End If
'        End If
'    End If
End Sub

Private Sub cmbCity_KeyPress(KeyAscii As Integer)
Dim txtSQL$

    If KeyAscii = 13 Then
        If cmbCity.ListIndex >= 0 Then Exit Sub
        If Len(Trim$(cmbCity.Text)) <= 0 Then Exit Sub
        If cmbCnty.ListIndex >= 0 Then
            txtSQL$ = "SELECT city_id, city_name FROM dbo.city WHERE country_id = " & cmbCnty.ItemData(cmbCnty.ListIndex) & " AND city_name like '" & Trim(FixQuote(cmbCity.Text)) & "%' ORDER BY city_name"
        Else
            txtSQL$ = "SELECT city_id, city_name FROM dbo.city WHERE city_name like '" & Trim(FixQuote(cmbCity.Text)) & "%' ORDER BY city_name"
        End If
        Call LoadBox(cmbCity, txtSQL$, 0)
        cmb.clear
        txtItem(0).Text = ""
    End If

End Sub

Private Sub cmbCity_LostFocus()
Dim txtSQL$

    If cmbCity.ListIndex >= 0 Then Exit Sub
    If Len(Trim$(cmbCity.Text)) <= 0 Then Exit Sub
    If cmbCnty.ListIndex >= 0 Then
        txtSQL$ = "SELECT city_id, city_name FROM dbo.city WHERE country_id = " & cmbCnty.ItemData(cmbCnty.ListIndex) & " AND city_name like '" & Trim(FixQuote(cmbCity.Text)) & "%' ORDER BY city_name"
    Else
        txtSQL$ = "SELECT city_id, city_name FROM dbo.city WHERE city_name like '" & Trim(FixQuote(cmbCity.Text)) & "%' ORDER BY city_name"
    End If
    Call LoadBox(cmbCity, txtSQL$, 0)
    cmb.clear
    txtItem(0).Text = ""
End Sub

Private Sub cmbCnty_Click()
'Dim txtSQL$
'
'    If loading = False Then
'        If gMODIFY = False Then
'            If cmbCnty.ListIndex > -1 Then
'                txtSQL$ = "select city_id, city_name FROM city WHERE country_id = " & cmbCnty.ItemData(cmbCnty.ListIndex) & " ORDER BY city_name"
'                Call LoadBox(cmbCity, txtSQL$, 0)
'            End If
'        End If
'    End If
'
End Sub


Private Sub cmbCnty_KeyPress(KeyAscii As Integer)
Dim txtSQL$
    
    If KeyAscii = 13 Then
        If cmbCnty.ListIndex >= 0 Then Exit Sub
        If Len(Trim$(cmbCnty.Text)) <= 0 Then Exit Sub
        txtSQL$ = "SELECT DISTINCT country_id, rtrim(country_name) FROM dbo.country WHERE country_name like '" & FixQuote(Trim$(cmbCnty.Text)) & "%' ORDER by rtrim(country_name)"
        Call LoadBox(cmbCnty, txtSQL$, 0)
        cmbCity.clear
        cmb.clear
        txtItem(0).Text = ""
    End If
End Sub

Private Sub cmbCnty_LostFocus()
Dim txtSQL$

    If cmbCnty.ListIndex >= 0 Then Exit Sub
    If Len(Trim$(cmbCnty.Text)) <= 0 Then Exit Sub
    txtSQL$ = "SELECT DISTINCT country_id, rtrim(country_name) FROM dbo.country WHERE country_name like '" & FixQuote(Trim$(cmbCnty.Text)) & "%' ORDER by rtrim(country_name)"
    Call LoadBox(cmbCnty, txtSQL$, 0)
    cmbCity.clear
    cmb.clear
    txtItem(0).Text = ""
End Sub

Private Sub cmbDay_Click()
Dim txtSQL$
    'If Loading = False Then
    If gMODIFY = False Then
        txtSQL$ = "SELECT DISTINCT supplier_view.country_id, supplier_view.city_id, city.city_name, country.country_name"
        txtSQL$ = txtSQL$ & " FROM ((package_detail_supplier INNER JOIN supplier_view"
        txtSQL$ = txtSQL$ & " ON package_detail_supplier.supplier_id = supplier_view.supplier_id)"
        txtSQL$ = txtSQL$ & " INNER JOIN city ON supplier_view.city_id = city.city_id)"
        txtSQL$ = txtSQL$ & " INNER JOIN country ON city.country_id = country.country_id"
        txtSQL$ = txtSQL$ & " WHERE package_id = " & Me.Tag & " AND start_day >= " & cmbDay.Text & " AND start_day < " & cmbDay.List(cmbDay.ListIndex) + 1 & ""
        txtSQL$ = txtSQL$ & " AND supplier_type = 1"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then 'there is a city assign to the selected day
            Call ChooseItem(cmbCnty, RECSET(0)("country_id"))
        Else 'no hotels found for this day
            cmbCnty.ListIndex = 0
        End If
    Else
        btnAdm(0).enabled = True
    End If
    Call cmbCnty_Click
End Sub

Private Sub cmd_Click(Index As Integer)
Dim daterange$

    Select Case Index:
    Case 0:     'Add
        If dtPick(0).Value > dtPick(1).Value Then
            MsgBox "Please check the date range", vbOKOnly, GetAppTitle
            Exit Sub
        End If
        
        daterange$ = Format(dtPick(0).Value, gDateFmt) & " - " & Format(dtPick(1).Value, gDateFmt)
        lstdates.AddItem daterange$

    Case 1:     'Remove
        If lstdates.ListCount <= 0 Then Exit Sub
        lstdates.RemoveItem lstdates.ListIndex

    End Select
    
End Sub

Private Sub dtPick_Click(Index As Integer)
    btnAdm(0).enabled = True
End Sub

Private Sub dtpick_DblClick(Index As Integer)
    btnAdm(0).enabled = True
End Sub

Private Sub Form_Activate()
Dim txtSQL$, startDate$, endDate$, dateRanges$
Dim i   As Integer
Dim iCity As Integer
Dim daterange$

    If Loading = True Then
        If lbl(0).Tag = "P" Then
            lbl(3).Caption = "Day of Package"
            cmbDay.Visible = True
            txtItem(2).Visible = False
            txtSQL$ = "SELECT no_days FROM package_header WHERE package_id = " & Me.Tag & ""
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                cmbDay.clear
                For i = 1 To RECSET(0)("no_days")
                    cmbDay.AddItem i
                    cmbDay.ItemData(cmbDay.NewIndex) = i
                Next i
                If gMODIFY = True Then
                    cmbDay.ListIndex = CInt(cmbDay.Tag) - 1
                Else
                    cmbDay.ListIndex = 0
                End If
            End If

            txtSQL$ = "SELECT MIN(start_date), MAX(end_date + no_days - 1) FROM package_price_view Where package_id = " & Me.Tag & " Group By package_id, no_days"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                If Not vb6IsNull(RECSET(0).fields(0).Value) Then
                    dtPick(0).Value = RECSET(0).fields(0).Value
                End If
                If Not vb6IsNull(RECSET(0).fields(1).Value) Then
                    'DTPick(1).Value = RECSET(0).fields(1).Value
                    dtPick(1).Value = "31 Mar 2050"
                End If
            End If
        Else
            lbl(3).Caption = "Day of Contract"
            cmbDay.Visible = False
            txtItem(2).Visible = True
            txtItem(2).Text = "1"
            btnAdm(2).enabled = True
        End If
        
        If gMODIFY = True Then
            
            lstdates.enabled = True
            cmd(0).enabled = True
            cmd(1).enabled = True
            
            btnAdm(2).enabled = False
            txtSQL$ = "SELECT DISTINCT country_id, country_name, city_name FROM itinerary_view WHERE city_id = " & cmbCity.Tag & ""
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                cmbCnty.AddItem Trim$(RECSET(0)("country_name"))
                cmbCnty.ListIndex = 0
                cmbCnty.enabled = False
                cmbCity.AddItem Trim$(RECSET(0)("city_name"))
                cmbCity.ListIndex = 0
                cmbCity.enabled = False
            End If
            cmb.AddItem cmb.Tag
            cmb.ListIndex = 0
            cmb.enabled = False
            For i = 1 To Len(chkDay(0).Tag)
                If mId(chkDay(0).Tag, i, 1) <> "-" Then
                    chkDay(i - 1).Value = vbChecked
                Else
                    chkDay(i - 1).Value = vbUnchecked
                End If
            Next i
            dtPick(0).Value = dtPick(0).Tag
            dtPick(1).Value = dtPick(1).Tag
            
           ''''daterange$ = Format(dtPick(0).Value, gDateFmt) & " - " & Format(dtPick(1).Value, gDateFmt)
           ''''lstdates.AddItem daterange$
            
            txtItem(2).Text = txtItem(2).Tag
            txtSQL$ = "SELECT description FROM itinerary_header WHERE itinerary_id = '" & cmb.Tag & "' AND trip_id = 0 and status = 1"
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    txtItem(0).Text = RECSET(0)("description")
                End If
        Else
            If lbl(0).Tag = "C" Then
                txtSQL$ = "SELECT contract.city_id, contract.country_id"
                txtSQL$ = txtSQL$ & " FROM contract WHERE contract_id= " & Me.Tag & ""
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    If RECSET(0)("country_id") > 0 Then
                        Call ChooseItem(cmbCnty, RECSET(0)("country_id"))
                        Call ChooseItem(cmbCity, RECSET(0)("city_id"))
                    Else
                        cmbCnty.ListIndex = 0
                    End If
                End If
            End If
        End If
        Loading = False
        If gMODIFY = False Then
            If cmbCnty.ListCount > 0 Then
                Call cmbCnty_Click
            End If
        End If
    End If
    
End Sub

Private Sub Form_Load()
Dim i As Integer
Dim txtSQL$

    Loading = True
    Set Callfrm = Screen.ActiveForm
    gCHANGE = False
    
    btnAdm(0).enabled = False
    
    'load lookup boxes
    If Not gMODIFY = True Then
        cmbCnty.clear
        txtSQL$ = "SELECT DISTINCT country_id, country_name FROM country ORDER BY country_name"
        Call LoadBox(cmbCnty, txtSQL$, -1)
    End If
    txtHrs.Text = "00"
    txtMins.Text = "00"
    txtSecs.Text = "00"
End Sub

Private Sub txtHrs_Click()
    btnAdm(0).enabled = True
End Sub

Private Sub txtHrs_GotFocus()
    'select text on focus
    txtHrs.SelStart = 0
    txtHrs.SelLength = Len(txtHrs)
End Sub

Private Sub txtHrs_KeyPress(KeyAscii As Integer)
    If KeyAscii <> 13 And KeyAscii <> 8 Then
        If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
    End If
End Sub

Private Sub txtitem_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 0 Then
        KeyCode = 0
    End If
End Sub
Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)

    If Index = 0 Then
        KeyAscii = 0
    End If
    
End Sub


Private Function get_DOW() As String
Dim sDOW As String
'---------------------------------------------------------------------------------------------------
'get_DOW returns string value for field days_of_week in package_detail and contract_detail_itinerary
'iv 05/9/01
'---------------------------------------------------------------------------------------------------
    sDOW = ""
    If chkDay(0).Value = vbChecked Then
        sDOW = "S"
    Else
        sDOW = "-"
    End If
    
    If chkDay(1).Value = vbChecked Then
        sDOW = sDOW & "M"
    Else
        sDOW = sDOW & "-"
    End If
    
    If chkDay(2).Value = vbChecked Then
        sDOW = sDOW & "T"
    Else
        sDOW = sDOW & "-"
    End If
    
    If chkDay(3).Value = vbChecked Then
        sDOW = sDOW & "W"
    Else
        sDOW = sDOW & "-"
    End If
    
    If chkDay(4).Value = vbChecked Then
        sDOW = sDOW & "R"
    Else
        sDOW = sDOW & "-"
    End If
    
    If chkDay(5).Value = vbChecked Then
        sDOW = sDOW & "F"
    Else
        sDOW = sDOW & "-"
    End If
    
    If chkDay(6).Value = vbChecked Then
        sDOW = sDOW & "J"
    Else
        sDOW = sDOW & "-"
    End If
    
    get_DOW = sDOW

End Function

Public Sub load_city()
Dim txtSQL$

    If Len(cmbCity.Text) > 0 And cmbCity.ListIndex < 0 Then
        txtSQL$ = "Select city_id, city_name from city_view WHERE city_name LIKE '" & FixQuote(cmbCity.Text) & "%'"
        Call LoadBox(cmbCity, txtSQL$, 0)
    End If
End Sub

Public Sub load_country()
Dim txtSQL$
If Len(cmbCnty.Text) > 0 And cmbCnty.ListIndex < 0 Then
        txtSQL$ = "Select country_id, country_name from country WHERE country_name LIKE '" & FixQuote(cmbCnty.Text) & "%'"
        Call LoadBox(cmbCity, txtSQL$, 0)
    End If
End Sub

Private Sub txtMins_Click()
    btnAdm(0).enabled = True
End Sub

Private Sub txtMins_GotFocus()
    'select text on focus
    txtMins.SelStart = 0
    txtMins.SelLength = Len(txtMins)
End Sub

Private Sub txtMins_KeyPress(KeyAscii As Integer)
    If KeyAscii <> 13 And KeyAscii <> 8 Then
        If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
    End If
End Sub

Private Sub txtSecs_Click()
    btnAdm(0).enabled = True
End Sub

Private Sub txtSecs_GotFocus()
    'select text on focus
    txtSecs.SelStart = 0
    txtSecs.SelLength = Len(txtSecs)
End Sub

Private Sub txtSecs_KeyPress(KeyAscii As Integer)
    If KeyAscii <> 13 And KeyAscii <> 8 Then
        If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
    End If
End Sub
