VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmRpt1 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Reports"
   ClientHeight    =   3330
   ClientLeft      =   150
   ClientTop       =   720
   ClientWidth     =   5370
   Icon            =   "frmRpt1.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3330
   ScaleWidth      =   5370
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Fra 
      Caption         =   "Date Range"
      Height          =   855
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   5055
      Begin MSComCtl2.DTPicker DTPick 
         Height          =   315
         Index           =   0
         Left            =   720
         TabIndex        =   6
         Top             =   360
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "dd MMM yyyy"
         Format          =   16449539
         CurrentDate     =   36803
      End
      Begin MSComCtl2.DTPicker DTPick 
         Height          =   315
         Index           =   1
         Left            =   3240
         TabIndex        =   8
         Top             =   360
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "dd MMM yyyy"
         Format          =   16449539
         CurrentDate     =   36803
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "&From:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   5
         Top             =   360
         Width           =   495
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "&To:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   1
         Left            =   2880
         TabIndex        =   7
         Top             =   360
         Width           =   375
      End
   End
   Begin VB.Frame Fra 
      Caption         =   "Group Range"
      Height          =   855
      Index           =   2
      Left            =   120
      TabIndex        =   24
      Top             =   120
      Width           =   5055
      Begin VB.ComboBox cmbGroup 
         Height          =   315
         Index           =   1
         Left            =   3240
         TabIndex        =   4
         Text            =   "cmbGroup"
         Top             =   360
         Width           =   1695
      End
      Begin VB.ComboBox cmbGroup 
         Height          =   315
         Index           =   0
         Left            =   720
         TabIndex        =   2
         Text            =   "cmbGroup"
         Top             =   360
         Width           =   1695
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "&To:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   9
         Left            =   2880
         TabIndex        =   3
         Top             =   360
         Width           =   375
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "&From:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   8
         Left            =   120
         TabIndex        =   1
         Top             =   360
         Width           =   495
      End
   End
   Begin VB.Frame Fra 
      Caption         =   "Other Selection Criteria "
      Height          =   1575
      Index           =   1
      Left            =   120
      TabIndex        =   9
      Top             =   1080
      Width           =   5055
      Begin VB.ComboBox cmbCountry 
         Height          =   315
         Left            =   720
         Style           =   2  'Dropdown List
         TabIndex        =   19
         Top             =   1080
         Width           =   1695
      End
      Begin VB.ComboBox cmbCity 
         Height          =   315
         Left            =   3240
         Style           =   2  'Dropdown List
         TabIndex        =   21
         Top             =   1080
         Width           =   1695
      End
      Begin VB.ComboBox cmbType 
         Height          =   315
         Left            =   3240
         Style           =   2  'Dropdown List
         TabIndex        =   17
         Top             =   720
         Width           =   1695
      End
      Begin VB.ComboBox cmbCr 
         Height          =   315
         Left            =   720
         Style           =   2  'Dropdown List
         TabIndex        =   15
         Top             =   720
         Width           =   1695
      End
      Begin VB.ComboBox cmbDate 
         Height          =   315
         Left            =   3240
         Style           =   2  'Dropdown List
         TabIndex        =   13
         Top             =   360
         Width           =   1695
      End
      Begin VB.ComboBox cmbStatus 
         Height          =   315
         Left            =   720
         Style           =   2  'Dropdown List
         TabIndex        =   11
         Top             =   360
         Width           =   1695
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "&Country:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   18
         Top             =   1080
         Width           =   615
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "&City:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   6
         Left            =   2520
         TabIndex        =   20
         Top             =   1080
         Width           =   615
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "&Type:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   4
         Left            =   2520
         TabIndex        =   16
         Top             =   720
         Width           =   615
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "&Creator:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   7
         Left            =   120
         TabIndex        =   14
         Top             =   720
         Width           =   615
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "&Status:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   10
         Top             =   360
         Width           =   615
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "&Order By:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   3
         Left            =   2520
         TabIndex        =   12
         Top             =   360
         Width           =   735
      End
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Close"
      Height          =   375
      Index           =   2
      Left            =   3960
      Style           =   1  'Graphical
      TabIndex        =   23
      Top             =   2880
      Width           =   1215
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Run Report"
      Height          =   375
      Index           =   0
      Left            =   2640
      Style           =   1  'Graphical
      TabIndex        =   22
      Top             =   2880
      Width           =   1215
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
End
Attribute VB_Name = "frmRpt1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Boolean

Private Sub btnsel_Click(Index As Integer)
    Call flemnu_Click(Index)
End Sub

Private Sub cmbCountry_Click()
Dim txtSQL$
    txtSQL$ = "SELECT city_id, city_name FROM city WHERE country_id = " & cmbCountry.ItemData(cmbCountry.ListIndex) & " ORDER BY city_name"
    Call LoadBox_wText(cmbCity, txtSQL$, 0, vALL)
End Sub

Private Sub cmbStatus_Click()

    If Loading Then
        Exit Sub
    Else
        gMODIFY = True
        Select Case cmbStatus.ListIndex
        Case 1:
            btnsel(2).Tag = "L"
        Case 2:
            btnsel(2).Tag = "P"
        Case 3:
            btnsel(2).Tag = "S"
        Case 4:
            btnsel(2).Tag = "I"
        Case 5:
            btnsel(2).Tag = "C"
        End Select
        
    End If

End Sub

Private Sub cmdTime_Click(Index As Integer)
Dim txt$, tmpdate$

    If Index = 0 Then
        If IsDate(DTPick(0).Value) Then
            tmpdate$ = DTPick(0).Value
        Else
            tmpdate$ = Format(Now, "mmm dd yyyy")
        End If
        txt = fGetDate("Select a Begin Date", tmpdate$)
        If IsDate(txt) Then
            DTPick(0).Value = Format(txt, "mmm dd yyyy")
        End If
    Else
        If IsDate(DTPick(1).Value) Then
            tmpdate$ = DTPick(1).Value
        Else
            tmpdate$ = Format(Now, "mmm dd yyyy")
        End If
        txt = fGetDate("Select an End Date", tmpdate$)
        If IsDate(txt) Then
            DTPick(1).Value = Format(txt, "mmm dd yyyy")
        End If
    End If
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim i As Integer
Dim j   As Integer
Dim sstat   As String
Dim sstat1  As String
Dim stDate, endDate, sRange As String
Dim frmTxt$
Dim frmGrpTxt$
Dim dOptDate As String
Dim rptName As String
Dim rptTitle As String
Dim sort() As String
Dim subfrmTxt() As String
Dim param() As String

    Select Case Index
    Case 0:
        For i = 0 To 1
            If Not IsDate(DTPick(i).Value) Then
                Call MsgBox("Please enter valid Dates.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        Next i
            
        If btnsel(0).Tag = 0 Then
            stDate = "Date(" & Year(DTPick(0).Value) & ", " & Month(DTPick(0).Value) & ", " & day(DTPick(0).Value) & ")"
            endDate = "Date(" & Year(DTPick(1).Value) & ", " & Month(DTPick(1).Value) & ", " & day(DTPick(1).Value) & ")"
            ReDim param(5)
            param(1) = CStr(Format(Trim$(DTPick(0).Value), "dd MMM yyyy"))
            param(2) = CStr(Format(Trim$(DTPick(1).Value), "dd MMM yyyy"))
            param(3) = CStr(cmbStatus.Text)
            param(4) = CStr(cmbDate.Text)
            param(5) = CStr(cmbCr.Text)
            ReDim sort(1)
            sort(1) = "+{package_header.creation_date}"
            frmTxt$ = "{package_header.creation_date} in " & stDate & " to " & endDate
            If cmbCr.ListIndex > 0 Then
                frmTxt$ = frmTxt$ & " AND {package_header.creator_id} = '" & mId(cmbCr.Text, 1, InStr(1, cmbCr.Text, "-") - 2) & "'"
            End If
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
            rptName = gRPTDIR & "package_status.rpt"
            rptTitle = "Package Status Report"
        
        ElseIf btnsel(0).Tag = 1 Then
            stDate = "Date(" & Year(DTPick(0).Value) & ", " & Month(DTPick(0).Value) & ", " & day(DTPick(0).Value) & ")"
            endDate = "Date(" & Year(DTPick(1).Value) & ", " & Month(DTPick(1).Value) & ", " & day(DTPick(1).Value) & ")"
            ReDim param(8)
            param(1) = CStr(Format(Trim$(DTPick(0).Value), "dd MMM yyyy"))
            param(2) = CStr(Format(Trim$(DTPick(1).Value), "dd MMM yyyy"))
            param(3) = CStr(cmbStatus.Text)
            param(4) = CStr(cmbDate.Text)
            param(5) = CStr(cmbType.Text)
            param(6) = CStr(cmbCr.Text)
            param(7) = CStr(cmbCountry.Text)
            param(8) = CStr(cmbCity.Text)
            
            If cmbStatus.ListIndex = 0 Then
                frmTxt$ = "{contract_view.create_date} in " & stDate & " to " & endDate
                ReDim sort(1)
                sort(1) = "+{contract_view.create_date}"
            Else
                frmTxt$ = "{contract_view.start_date} in " & stDate & " to " & endDate
                ReDim sort(1)
                sort(1) = "+{contract_view.start_date}"
            End If
            ReDim subfrmTxt(0)
            If cmbType.ListIndex > 0 Then
                frmTxt$ = frmTxt$ & " AND {contract_view.supplier_code} = " & cmbType.ItemData(cmbType.ListIndex) & ""
            End If
            If cmbCountry.ListIndex > 0 Then
                frmTxt$ = frmTxt$ & " AND {contract_view.country_id} = " & cmbCountry.ItemData(cmbCountry.ListIndex) & ""
            End If
            If cmbCity.ListIndex > 0 Then
                frmTxt$ = frmTxt$ & " AND {contract_view.city_id} = " & cmbCity.ItemData(cmbCity.ListIndex) & ""
            End If
            If cmbCr.ListIndex > 0 Then
                frmTxt$ = frmTxt$ & " AND {contract_view.creator_id} = '" & mId(cmbCr.Text, 1, InStr(1, cmbCr.Text, "-") - 1) & "'"
            End If
            frmGrpTxt = ""
            rptName = gRPTDIR & "contract_status.rpt"
            rptTitle = "Contract Status Report"
        
        ElseIf btnsel(0).Tag = 2 Then 'tour list rpt
            ReDim param(0)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            stDate = "Date(" & Year(DTPick(0).Value) & ", " & Month(DTPick(0).Value) & ", " & day(DTPick(0).Value) & ")"
            endDate = "Date(" & Year(DTPick(1).Value) & ", " & Month(DTPick(1).Value) & ", " & day(DTPick(1).Value) & ")"
            If cmbStatus.Text <> vALL Then
                frmTxt$ = "{tour_view.tour_id} IN [" & cmbStatus.ItemData(cmbStatus.ListIndex) & "]"
            Else
                If cmbDate.ListIndex = 0 Then
                    frmTxt$ = frmTxt & " {tour_view.creation_date} in " & stDate & " to " & endDate
                Else
                    frmTxt$ = frmTxt & " {tour_view.tour_date} in " & stDate & " to " & endDate
                End If
            End If
            frmGrpTxt = ""
            rptName = gRPTDIR & "Tour.rpt"
            rptTitle = "Tour List Report"
        
        ElseIf btnsel(0).Tag = 3 Then
            'build status string
            j = 0
            sstat = "["
            For i = 0 To 4
                If frmTour.chk(i).Value = vbChecked Then
                    sstat = sstat & frmTour.chk(i).Tag & ","
                    If i = 0 Then
                        sstat1 = "Confirmed"
                    ElseIf i = 1 Then
                        If Len(sstat1) > 0 Then
                            sstat1 = sstat1 & ", Operation"
                        Else
                            sstat1 = sstat1 & "Operation"
                        End If
                    ElseIf i = 2 Then
                        sstat1 = sstat1 & ", Cancelled"
                        If Len(sstat1) > 0 Then
                            'sstat1 = sstat1 & ", Cancelled"
                        Else
                            sstat1 = sstat1 & "Cancelled"
                        End If
                    ElseIf i = 3 Then
                        sstat1 = sstat1 & ", Option"
                        If Len(sstat1) > 0 Then
                            'sstat1 = sstat1 & ", Cancelled"
                        Else
                            sstat1 = sstat1 & "Option"
                        End If
                    ElseIf i = 4 Then
                        sstat1 = sstat1 & ", Cancelled Option"
                        If Len(sstat1) > 0 Then
                            'sstat1 = sstat1 & ", Cancelled"
                        Else
                            sstat1 = sstat1 & "Cancelled Option"
                        End If
                    End If
                    j = j + 1
                End If
            Next i

            sstat = mId(sstat, 1, Len(sstat) - 1) & "]"
            
            If j = 0 Then
                MsgBox " Please check at least one reservation status", vbOKOnly, GetAppTitle
                Exit Sub
            End If
            
            j = 0
            i = 0
            For i = cmbGroup(0).ItemData(cmbGroup(0).ListIndex) To cmbGroup(1).ItemData(cmbGroup(1).ListIndex)
                sRange = sRange & i & ","
            Next i
                sRange = mId(sRange, 1, Len(sRange) - 1)
            frmTxt$ = "{lookup.type} = 'FIT PRICE CATEGORY' AND {fit_trip_supplier_view.supplier_type} = 0 AND {tour_view.tour_id} = " & Me.Tag & "  AND {tour_view.group_id} IN [" & sRange & "]"
            If InStr(1, sstat, "Q") > 0 Then
                If MsgBox("Do you want to include Confirmed Reservations which have passed their deposit date?", vbYesNo, GetAppTitle) = vbYes Then
                    frmTxt$ = frmTxt$ & " AND {trip_header.status1} IN " & sstat & ""
                    sstat1 = sstat1 & "  ( includes Confirmed Reservations which have passed their deposit date )"
                Else
                    dOptDate = "Date(" & Year(Now) & ", " & Month(Now) & ", " & day(Now) & ")"
                    frmTxt$ = frmTxt$ & " AND {trip_header.status1} IN " & sstat & " AND {trip_header.option_date} < " & dOptDate & ""
                    sstat1 = sstat1 & " ( NOT includes Quotations which have passed their deposit date )"
                End If
            Else
                frmTxt$ = frmTxt$ & " AND {trip_header.status1} IN sstat "
            End If
            frmGrpTxt = ""
            ReDim param(3)
            param(1) = CStr(frmTour.cboTour.Text)
            param(2) = CStr(cmbGroup(0).Text & " - " & cmbGroup(1).Text)
            param(3) = CStr(sstat1)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            rptName = gRPTDIR & "tour_pack_range.rpt"
            rptTitle = "Tour Activity Package (Group Range)"

        End If
        
        If btnsel(0).Tag = 0 Then
            If cmbStatus.ListIndex > 0 Then
                frmTxt$ = frmTxt$ & " AND {package_header.status1} = '" & btnsel(2).Tag & "'"
            End If
        ElseIf btnsel(0).Tag = 1 Then
            If cmbStatus.ListIndex > 0 Then
                frmTxt$ = frmTxt$ & " AND {contract_view.status1} = '" & btnsel(2).Tag & "'"
            End If
        End If
        
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                
     Case 2:   'close
        Unload Me
    
    End Select

        
End Sub

Private Sub Form_Activate()
Dim txtSQL$

    If Loading = True Then
        If btnsel(0).Tag = 0 Then
            cmbDate.AddItem "Creation Date"
            cmbType.enabled = False
            cmbCountry.enabled = False
            cmbCity.enabled = False
            fra(0).Visible = True
            fra(2).Visible = False
        ElseIf btnsel(0).Tag = 1 Then
            cmbDate.AddItem "Creation Date"
            cmbDate.AddItem "Contract Date"
            cmbType.enabled = True
            cmbCountry.enabled = True
            cmbCity.enabled = True
            fra(0).Visible = True
            fra(2).Visible = False
            txtSQL$ = "SELECT id, description FROM lookup WHERE lookup.type = 'CONTRACT TYPE' and id NOT IN (0, 3, 6, 9, 11) ORDER BY description"
            Call LoadBox_wText(cmbType, txtSQL$, 0, vALL)
                    
            txtSQL$ = "SELECT country_id, country_name FROM country ORDER by country_name"
            Call LoadBox_wText(cmbCountry, txtSQL$, 0, vALL)
            
            txtSQL$ = "SELECT city_id, city_name FROM city ORDER BY city_name"
            Call LoadBox_wText(cmbCity, txtSQL$, 0, vALL)
        
        ElseIf btnsel(0).Tag = 2 Then
            cmbDate.AddItem "Creation Date"
            cmbDate.AddItem "Tour Date"
            cmbType.enabled = False
            cmbCountry.enabled = False
            cmbCity.enabled = False
            fra(0).Visible = True
            fra(2).Visible = False
        
        ElseIf btnsel(0).Tag = 3 Then
            cmbGroup(0).enabled = True
            cmbGroup(1).enabled = True
            cmbType.enabled = False
            cmbCountry.enabled = False
            cmbCity.enabled = False
            fra(0).Visible = False
            fra(2).Visible = True
            txtSQL$ = "SELECT DISTINCT group_id, group_desc FROM tour_view WHERE tour_id = " & Me.Tag & " AND group_id > 0 ORDER BY group_id"
            Call LoadBox(cmbGroup(0), txtSQL$, 0)
            Call LoadBox(cmbGroup(1), txtSQL$, 0)
        End If
 
        txtSQL$ = "SELECT 0, usr_id + ' - ' + usr_name  FROM users ORDER BY usr_id"
        Call LoadBox_wText(cmbCr, txtSQL$, 0, vALL)
        If cmbDate.ListCount > 0 Then
            cmbDate.ListIndex = 0
        End If
    End If
    Loading = False
End Sub

Private Sub Form_Load()
Dim txtSQL$
    
    Loading = True
    DTPick(0).Value = Now
    DTPick(1).Value = Now
    
    If frmTour.Tag = "T" Then
        lbl(2).Caption = "Tours: "
        txtSQL$ = "SELECT DISTINCT tour_id, CONVERT(varchar(5), tour_id) + ' - ' + description as tour FROM tour WHERE package_id = 0"
        'Call LoadBox(cmbStatus, txtSQL$, 0)
        Call LoadBox_wText(cmbStatus, txtSQL$, 0, vALL)
    Else
        cmbStatus.AddItem vALL
        cmbStatus.AddItem "Loading"
        cmbStatus.AddItem "Pending"
        cmbStatus.AddItem "On Sale"
        cmbStatus.AddItem "Internal Sale Only"
        cmbStatus.AddItem "Closed"
        cmbStatus.ListIndex = 0
    End If
End Sub

