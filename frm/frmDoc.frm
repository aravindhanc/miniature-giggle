VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form frmDoc 
   Caption         =   "Documents"
   ClientHeight    =   9735
   ClientLeft      =   270
   ClientTop       =   945
   ClientWidth     =   13020
   ForeColor       =   &H80000008&
   Icon            =   "frmDoc.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   9735
   ScaleWidth      =   13020
   Begin VB.Frame Frame4 
      Caption         =   "Select Invoice:"
      Height          =   735
      Left            =   3600
      TabIndex        =   23
      Top             =   2400
      Width           =   3255
      Begin VB.CheckBox chkOpt 
         Caption         =   "Non Commission"
         Height          =   255
         Index           =   3
         Left            =   1440
         TabIndex        =   26
         Top             =   360
         Width           =   1695
      End
      Begin VB.CheckBox chkOpt 
         Caption         =   "Invoice"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   24
         Top             =   360
         Width           =   975
      End
   End
   Begin VB.CheckBox chkAll 
      Alignment       =   1  'Right Justify
      Caption         =   "Select All?"
      Height          =   375
      Left            =   2280
      TabIndex        =   22
      Top             =   3240
      Width           =   1215
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "Search"
      Height          =   375
      Left            =   5760
      TabIndex        =   18
      Top             =   3240
      Width           =   1095
   End
   Begin VB.Frame Frame3 
      Height          =   2055
      Left            =   3600
      TabIndex        =   13
      Top             =   120
      Width           =   3255
      Begin VB.CheckBox chkPastDates 
         Caption         =   "Include Past Tour Series"
         Height          =   375
         Left            =   1080
         TabIndex        =   25
         Top             =   840
         Width           =   2055
      End
      Begin VB.ComboBox cmbGroup 
         Height          =   315
         Left            =   120
         TabIndex        =   15
         Text            =   "cmbGroup"
         Top             =   1560
         Width           =   2535
      End
      Begin VB.ComboBox cmbTour 
         Height          =   315
         Left            =   120
         TabIndex        =   14
         Text            =   "cmbTour"
         Top             =   480
         Width           =   3015
      End
      Begin VB.Label lbl 
         Caption         =   "Select a Departure:"
         Height          =   255
         Index           =   4
         Left            =   120
         TabIndex        =   17
         Top             =   1320
         Width           =   1455
      End
      Begin VB.Label lbl 
         Caption         =   "Select a Tour:"
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   16
         Top             =   240
         Width           =   1815
      End
   End
   Begin VB.Frame fmePax 
      Caption         =   "Select Passenger(s) :"
      Height          =   2895
      Left            =   6960
      TabIndex        =   11
      Top             =   120
      Width           =   6015
      Begin VB.ListBox lstPax 
         Height          =   2310
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   12
         Top             =   240
         Width           =   5775
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1575
      Left            =   120
      TabIndex        =   6
      Top             =   120
      Width           =   3375
      Begin VB.ComboBox cmbComp 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   120
         Style           =   2  'Dropdown List
         TabIndex        =   8
         Top             =   480
         Width           =   3075
      End
      Begin VB.ComboBox cmbOff 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   120
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   1080
         Width           =   3075
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Select a &Company:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   10
         Top             =   240
         Width           =   1455
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Select an &Office:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   9
         Top             =   840
         Width           =   1455
      End
   End
   Begin MSComctlLib.ListView lstTrip 
      Height          =   5175
      Left            =   120
      TabIndex        =   1
      Top             =   3720
      Width           =   12855
      _ExtentX        =   22675
      _ExtentY        =   9128
      MultiSelect     =   -1  'True
      LabelWrap       =   -1  'True
      HideSelection   =   0   'False
      AllowReorder    =   -1  'True
      FullRowSelect   =   -1  'True
      _Version        =   393217
      ForeColor       =   8388608
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      NumItems        =   0
   End
   Begin VB.Frame Frame2 
      Caption         =   "Select &Documents :"
      Height          =   735
      Left            =   120
      TabIndex        =   0
      Top             =   2400
      Width           =   3375
      Begin VB.CheckBox chkOpt 
         Caption         =   "Voucher"
         Height          =   255
         Index           =   2
         Left            =   1800
         TabIndex        =   20
         Top             =   360
         Width           =   1215
      End
      Begin VB.CheckBox chkOpt 
         Caption         =   "Itinerary"
         Height          =   255
         Index           =   1
         Left            =   360
         TabIndex        =   19
         Top             =   360
         Width           =   1215
      End
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   0
      ScaleHeight     =   615
      ScaleWidth      =   13020
      TabIndex        =   4
      Top             =   9120
      Width           =   13020
      Begin VB.CommandButton btnSel 
         Caption         =   "&Close"
         Height          =   375
         Index           =   8
         Left            =   11760
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   120
         Width           =   1095
      End
      Begin VB.CommandButton btnSel 
         Caption         =   "&Send"
         Enabled         =   0   'False
         Height          =   375
         Index           =   2
         Left            =   2640
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   120
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.CommandButton btnSel 
         Caption         =   "View/Print"
         Height          =   375
         Index           =   0
         Left            =   840
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   120
         Width           =   1215
      End
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "List of Reservations:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   21
      Top             =   3300
      Width           =   1575
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "View/Print"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Print"
         Enabled         =   0   'False
         Index           =   1
         Shortcut        =   ^P
         Visible         =   0   'False
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Send"
         Enabled         =   0   'False
         Index           =   2
         Visible         =   0   'False
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   5
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Update Document Date for Selected Reservations"
         Index           =   6
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   7
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   8
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu optmnu 
         Caption         =   "Add Reservation to &Queue"
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Remove Reservation from Queue"
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   2
         Visible         =   0   'False
      End
      Begin VB.Menu optmnu 
         Caption         =   "Select &All"
         Index           =   3
         Visible         =   0   'False
      End
   End
End
Attribute VB_Name = "frmDoc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' dc-mod #0749 2013-06-05 change clipcontrols to true in order for screen repaint correctly in windows 7
' dc-mod #1541 2013-08-15 Tour Series reports, default to current season
' kt-mod #APP-2915  2015-08-12 Antarctica Flights Invoice not working for tour class Itin TBA
' kt-mod #APP-4245  2016-09-08 Tour Sales Team Invoice Changes
Option Explicit

Public sortFlag         As Integer 'use on click on date column in lsttrip
Public psOrder          As String 'use on click col3(date) for order
Dim Loading             As Boolean
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean

' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

' dc-mod #1541
Dim sKeyword As String
Private Sub chkPastDates_Click()
    If Len(sKeyword) > 0 Then
        cmbTour.Text = sKeyword
    End If
    cmbTour_LostFocus
End Sub
' end

Private Sub btnsel_Click(Index As Integer)
    Call flemnu_Click(Index)
End Sub

Private Sub chkAll_Click()
Dim i
    
    For i = 1 To lstTrip.ListItems.count
        If chkAll.Value = vbChecked Then
            lstTrip.ListItems(i).Selected = True
        Else
            lstTrip.ListItems(i).Selected = False
        End If
    Next i
    
End Sub

Private Sub cmbComp_Click()
Dim i As Integer
Dim txtSQL$

    For i = chkOpt.LBound To chkOpt.UBound
        If chkOpt(i).Value = vbChecked Then
            Call opt_Click(i)
            Exit For
        End If
    Next i
    
    txtSQL$ = "SELECT office_id, RTRIM(CONVERT(varchar(3), office_id)) + ' - ' + office_name FROM office WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND office_id > 0"
    Call LoadBox(cmbOff, txtSQL, 0)
    txtSQL$ = "SELECT office_id FROM users where usr_id = '" & FixQuote(gUSRID) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        Call ChooseItem(cmbOff, RECSET(0)("office_id"))
    Else
        Call ChooseItem(cmbOff, 0)
    End If

End Sub

Private Sub cmbOff_Click()
    Dim i As Integer
    For i = chkOpt.LBound To chkOpt.UBound
        If chkOpt(i).Value = vbChecked Then
            Call opt_Click(i)
            Exit For
        End If
    Next i
    cmbTour.clear
    cmbGroup.clear
    
End Sub

Private Sub cmbTour_Change()

    If cmbTour.ListIndex < 0 Then
        cmbComp.enabled = True
        cmbOff.enabled = True
    End If
    
End Sub

Private Sub cmbTour_Click()
Dim txtSQL$

    cmbGroup.clear
    If Len(cmbTour.List(cmbTour.ListIndex)) > 0 Then
       txtSQL$ = "SELECT DISTINCT group_id, group_desc, convert(datetime, group_desc) FROM dbo.tour (nolock) WHERE tour_id = " & cmbTour.ItemData(cmbTour.ListIndex) & " AND package_id > 0 ORDER BY convert(datetime, group_desc)"
       Call LoadBox(cmbGroup, txtSQL, 0)
    End If
    cmbComp.enabled = False
    cmbOff.enabled = False
   
End Sub

Private Sub cmbTour_KeyPress(KeyAscii As Integer)
Dim txtSQL$
    If KeyAscii = vbKeyReturn Then
        If Len(Trim(cmbTour.Text)) <= 0 Then Exit Sub
        If IsNumeric(cmbTour.Text) = True Then
            txtSQL = "SELECT DISTINCT tour_id, description FROM dbo.tour (nolock) WHERE tour_id = " & Val(cmbTour.Text)
        Else
            ' dc-mod #1541
            sKeyword = cmbTour.Text
            ' end
            If chkPastDates.Value = vbChecked Then
                txtSQL = "SELECT DISTINCT tour_id, description FROM dbo.tour (nolock) WHERE description like '" & Trim(FixQuote(cmbTour.Text)) & "%'"
            Else
                txtSQL = "SELECT DISTINCT tour_id, max(description) as description FROM dbo.tour (nolock) WHERE description like '" & Trim(FixQuote(cmbTour.Text)) & "%'"
                If chkPastDates.Value = vbChecked Then
                    'Do Nothing
                Else
                    txtSQL$ = txtSQL$ & " GROUP BY tour_id HAVING MAX(tour_date) >= DateAdd(m, -6, getdate())"
                End If
            End If
        End If
        txtSQL$ = txtSQL$ & " ORDER BY description, tour_id"
        cmbTour.clear
        If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
            Do Until RECSET(0).EOF
                cmbTour.AddItem RECSET(0)("tour_id") & " - " & RECSET(0)("description")
                cmbTour.ItemData(cmbTour.NewIndex) = RECSET(0)("tour_id")
            RECSET(0).MoveNext
            Loop
            ' dc-mod #1541
            ChooseText_wTourId cmbTour, cmbTour.Text
            ' end
        End If
    End If

End Sub

Private Sub cmbTour_LostFocus()
Dim txtSQL$
    If Loading Then Exit Sub
    
    If cmbTour.ListIndex >= 0 Then Exit Sub
    If Len(Trim(cmbTour.Text)) <= 0 Then Exit Sub
    If IsNumeric(cmbTour.Text) = True Then
        txtSQL = "SELECT DISTINCT tour_id, description FROM dbo.tour (nolock) WHERE tour_id = " & Val(cmbTour.Text)
    Else
        If chkPastDates.Value = vbChecked Then
            txtSQL = "SELECT DISTINCT tour_id, description FROM dbo.tour (nolock) WHERE description like '" & Trim(FixQuote(cmbTour.Text)) & "%'"
        Else
            ' dc-mod #1541
            sKeyword = cmbTour.Text
            ' end
            txtSQL = "SELECT DISTINCT tour_id, max(description) as description FROM dbo.tour (nolock) WHERE description like '" & Trim(FixQuote(cmbTour.Text)) & "%'"
            If chkPastDates.Value = vbChecked Then
                'Do Nothing
            Else
                txtSQL$ = txtSQL$ & " GROUP BY tour_id HAVING MAX(tour_date) >= DateAdd(m, -6, getdate())"
            End If
        End If
    End If
    txtSQL$ = txtSQL$ & " ORDER BY description, tour_id"
    cmbTour.clear
    If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
        Do Until RECSET(0).EOF
            cmbTour.AddItem RECSET(0)("tour_id") & " - " & RECSET(0)("description")
            cmbTour.ItemData(cmbTour.NewIndex) = RECSET(0)("tour_id")
        RECSET(0).MoveNext
        Loop
        ' dc-mod #1541
        ChooseText_wTourId cmbTour, cmbTour.Text
        ' end
    End If

End Sub

Private Sub cmdSearch_Click()
Dim txtSQL$
Dim i As Integer
Dim status2 As String
Dim Selected As Integer

    
    lstTrip.ListItems.clear
    lstTrip.Sorted = False
    
    Selected = 0
    For i = 0 To chkOpt.count - 1
        If chkOpt(i).Value = vbChecked Then
            Selected = Selected + 1
        End If
    Next
    If Selected = 0 Then
        Call MsgBox("You must select at least one document type to search for.", vbOKOnly, "Notice")
        Exit Sub
    ElseIf Selected > 1 Then
        If cmbOff.enabled = True Then
            Call MsgBox("You can only select one document type to process at a time.", vbOKOnly, "Notice")
            Exit Sub
        End If
    End If
    
    txtSQL$ = "SELECT DISTINCT t.trip_id, dbo.udf_gettourcodes(t.trip_id) as tourcodes, group_name, start_date, name, leave_date, city, e_mail, fax, t.market_code, ISNULL(lookup.description,'') AS market, country_name, status2 " & _
        "FROM dbo.trip_header as t " & _
        "LEFT JOIN fit_Trip_detail_supplier ftds " & _
        "ON ftds.trip_id = t.trip_id " & _
        "AND supplier_type = 0 " & _
        "LEFT JOIN tour ON  tour.package_id = ftds.package_id AND tour.tour_date = ftds.detail_date " & _
        "LEFT JOIN dbo.customer ON (t.customer_id = customer.customer_id) " & _
        "LEFT JOIN dbo.country ON dbo.customer.country_id = dbo.country.country_id " & _
        "LEFT JOIN dbo.lookup ON (t.market_code = lookup.id AND lookup.type = 'MARKETING CODE') "
    'KC F0051, 10 Sep 2008
    'Search for docs/invoices by tour
    If cmbTour.ListIndex > -1 Then
        txtSQL$ = txtSQL$ & " WHERE tour_id = " & cmbTour.ItemData(cmbTour.ListIndex) & " and group_id = " & cmbGroup.ItemData(cmbGroup.ListIndex)
    Else
        If (chkOpt(0).Value = vbChecked) Or (chkOpt(3).Value = vbChecked) Then
            txtSQL$ = txtSQL$ & "WHERE status2 = 'I' AND company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND t.office_id = " & cmbOff.ItemData(cmbOff.ListIndex)
        End If
        If chkOpt(1).Value = vbChecked Or chkOpt(2).Value = vbChecked Then
            If (chkOpt(0).Value = vbChecked) Or (chkOpt(3).Value = vbChecked) Then
                txtSQL$ = txtSQL$ & "OR "
            Else
                txtSQL$ = txtSQL$ & "WHERE "
            End If
            txtSQL$ = txtSQL$ & "status2 = 'D' AND company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND t.office_id = " & cmbOff.ItemData(cmbOff.ListIndex)
        End If
    End If
    
    If sortFlag = 1 Or sortFlag = 2 Then
        If psOrder = "Asc" Then
            psOrder = "DESC"
        Else
            psOrder = "ASC"
        End If
        If sortFlag = 1 Then
            txtSQL$ = txtSQL & " ORDER BY start_date " & psOrder & ""
        Else
            txtSQL$ = txtSQL & " ORDER BY leave_date " & psOrder & ""
        End If
        sortFlag = 0
    Else
        txtSQL$ = txtSQL & " ORDER BY start_date ASC"
    End If
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        Do Until RECSET(0).EOF
            i = i + 1
            status2 = ""
            Select Case RECSET(0)("status2")
            Case "I":
                status2 = "Invoice"
            Case "D":
                status2 = "Itinerary/Vouchers"
            End Select
            lstTrip.ListItems.Add , "t" & RECSET(0)("trip_id"), RECSET(0)("trip_id")
            lstTrip.ListItems(lstTrip.ListItems.count).subItems(1) = RECSET(0)("tourcodes") & ""
            lstTrip.ListItems(lstTrip.ListItems.count).subItems(2) = RECSET(0)("group_name") & ""
            lstTrip.ListItems(lstTrip.ListItems.count).subItems(3) = Format(RECSET(0)("start_date"), gDateFmt)
            lstTrip.ListItems(lstTrip.ListItems.count).subItems(4) = RECSET(0)("market_code")
            lstTrip.ListItems(lstTrip.ListItems.count).subItems(5) = RECSET(0)("market")
            If Not vb6IsNull(RECSET(0)("name")) Then
                lstTrip.ListItems(lstTrip.ListItems.count).subItems(6) = RECSET(0)("name")
            Else
                lstTrip.ListItems(lstTrip.ListItems.count).subItems(6) = ""
            End If
            lstTrip.ListItems(lstTrip.ListItems.count).subItems(7) = RECSET(0)("leave_date") & ""
            lstTrip.ListItems(lstTrip.ListItems.count).subItems(8) = RECSET(0)("country_name") & ""
            lstTrip.ListItems(lstTrip.ListItems.count).subItems(9) = RECSET(0)("city") & ""
            lstTrip.ListItems(lstTrip.ListItems.count).subItems(10) = RECSET(0)("e_mail") & ""
            lstTrip.ListItems(lstTrip.ListItems.count).subItems(11) = RECSET(0)("fax") & ""
            lstTrip.ListItems(lstTrip.ListItems.count).subItems(12) = status2 & ""
            RECSET(0).MoveNext
        Loop
    End If
    lstTrip.SelectedItem = Nothing
    
    If chkOpt(1).Value = vbChecked Then   'Itinerary
        'Select the first item if the option selected is Itinerary
        If lstTrip.ListItems.count > 0 Then
            fmePax.Visible = True
            lstTrip.ListItems(1).Selected = True
            If chkOpt(1).Value = vbChecked Then
                Call lstTrip_Click
            End If
        Else
            fmePax.Visible = False
        End If
    Else
        fmePax.Visible = False
    End If

End Sub

Private Sub flemnu_Click(Index As Integer)
Dim i As Long
Dim j As Long
Dim x As Integer
Dim trips$, tmpString$
Dim s As String
Dim txtSQL$
Dim bFlag As Boolean
Dim frmPax As String
Dim paxRead As Integer
Dim Paxid As String
Dim totalPax As Integer
Dim frmTxt$
Dim frmGrpTxt$
Dim sort() As String
Dim subfrmTxt() As String
Dim param() As String
Dim rptTitle As String
Dim rptName As String
Dim Printer As String, Driver As String, Port As String
Dim Orientation As Integer, Source As Integer
Dim rptName2 As String
Dim NTSB As Boolean
Dim Office As Integer
Dim Country As Integer
Dim Market As Integer
Dim paxlist As String
Dim captains_choice As Integer
Dim ANT As Boolean
Dim gwtravel As Integer
Dim cmd As ADODB.Command
Dim AWP As Boolean
Dim allways As Integer
Dim brand As Integer
Dim antarcticaflights As Integer

frmTxt$ = ""
frmGrpTxt = ""
ReDim sort(0)
ReDim subfrmTxt(0)
ReDim param(0)
    
    Select Case Index
    Case 0, 1:     'view or print
    
        If lstTrip.SelectedItem Is Nothing Then
            Call MsgBox("No Reservations Have Been Selected.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        'check if all selected items are the same market_code

        If (chkOpt(0).Value = vbChecked) Or (chkOpt(3).Value = vbChecked) Then     'Invoice
            trips$ = ""
            trips$ = pfTrips_string
            AWP = False
            'loop through lsttrip
            For i = 1 To lstTrip.ListItems.count
                If lstTrip.ListItems(i).Selected = True And (lstTrip.ListItems(i).subItems(12) = "Invoice" Or cmbTour.ListIndex > -1) Then
                
                    trips$ = lstTrip.ListItems(i).Text
                    frmTxt$ = "{trip_header_view.trip_id} in [" & trips$ & "]"
                
                    ANT = False
                    AWP = False
                
                    brand = 1
                    ' APP-4245
                    txtSQL$ = "SELECT brand, department_id FROM dbo.trip_header_view (nolock) WHERE trip_id = " & trips$
                    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                        If Not IsNull(RECSET(0)("brand")) Then
                            brand = RECSET(0)("brand")
                        End If
                    End If
                
                    'KC Mod 1794 7/7/5
                    'If Hampton office and customer is NZ, print NZ invoice.
                    Office = cmbOff.ItemData(cmbOff.ListIndex)
                    ' APP-4245 Start
                    If RECSET(0)("department_id") = "105" And (brand = 10 Or brand = 20) Then Office = 18
                    ' APP-4245 End
                    If Office = 1 Or Office = 14 Then 'if hampton or Connections office
                        Set cmd = New ADODB.Command
                        cmd.ActiveConnection = gDB
                        cmd.CommandText = "dbo.usp_get_cust_country_from_trip_header"
                        cmd.Parameters.Append cmd.CreateParameter("@trip", adInteger, adParamInput, , trips)
                        cmd.Parameters.Append cmd.CreateParameter("@country", adSmallInt, adParamOutput, , 0)
                        cmd.Parameters.Append cmd.CreateParameter("@market", adSmallInt, adParamOutput, , 0)
                        cmd.Execute Options:=adExecuteNoRecords
                        Country = cmd(1).Value
                        Market = cmd(2).Value
                        Set cmd = Nothing
                        If (brand <> 13 Or Office = 1) And (Country = 79) Then  'NZ
                            Office = 7
                        'KC 9 Oct 2006
                        'Mod 2166
                        'If customer is in US/Canada, get LA invoice
                        'KC Mod 2407, 5 July 2007
                        'add Brazil, Mexico, and Argentina
                        ElseIf (brand <> 13 Or Office = 1) And (Country = 1 Or Country = 46 Or Country = 45 Or Country = 70 Or Country = 95) Then   'USA/Canada
                            Office = 9
                        'KC 16 July 2006
                        'Mod 2037
                        'If UK/Europe/German market code, get UK invoice
                        ElseIf (brand <> 13 Or Office = 1) And (Market = 7 Or Market = 8 Or Market = 9) Then
                            'Market in UK, Europe, or Germany
                            Office = 8
                        End If
                    ElseIf Office = 18 Then
                        ' #APP-2915
                        txtSQL$ = "SELECT DISTINCT brand_id FROM dbo.fit_trip_detail_supplier (nolock) WHERE trip_id = " & trips & " AND brand_id = 20"
                        'txtSQL$ = "SELECT distinct tour_classification_id FROM dbo.fit_trip_detail_supplier (nolock) WHERE trip_id = " & trips & " AND tour_classification_id = 47"
                        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                            If Not IsNull(RECSET(0)("brand_id")) Then
                                ANT = True
                            End If
                        End If
                    'All Ways Travel office
                    ElseIf Office = 20 Then
'                        txtSQL$ = "SELECT count(*) as cnt FROM dbo.fit_trip_detail_supplier (nolock) WHERE dbo.fit_trip_detail_supplier.trip_id = " & trips & " AND package_id > 0 AND supplier_type = 0 AND brand_id = 18"
'                        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
'                            If CInt(RECSET(0)("cnt")) > 0 Then
'                                AWP = True
'                            End If
'                        End If
                        If brand = 10 Then
                            AWP = False
                        Else
                            AWP = True
                        End If
                        
                    End If
                    rptTitle = "Invoice"
                    
                    ReDim param(8)
                    param(1) = ""
                    param(2) = ""
                    param(3) = ""
                    param(4) = ""
                    param(5) = ""
                    'For Top Deck Bookings there is a visa page which is required
                    'to be printed along with the invoice.
                    'The visa page is determined by a code in the comments field
                    'of a particular layour item, ie...Visa-HTAC
                    ' #810 - Remove from Invoices coding relating to 'VISA' KT 11/3/14
'                    txtSQL$ = "SELECT RTRIM(SUBSTRING(comments3, CHARINDEX('-', comments3) + 1, 50)) AS VisaCode FROM dbo.fit_trip_detail_supplier (nolock) WHERE trip_id = " & trips & " AND supplier_type = 5 AND room_type_id = 198"
'                    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
'                        Do While Not RECSET(0).EOF
'                            If param(5) = "" Then
'                                param(5) = Trim(RECSET(0)("VisaCode"))
'                            Else
'                                param(5) = param(5) + "-" + Trim(RECSET(0)("VisaCode"))
'                            End If
'                            RECSET(0).MoveNext
'                        Loop
'                    Else 'if SQL statement fails
'                        param(5) = ""
'                    End If
    
                    param(6) = 0
                    param(7) = "N"
                    If chkOpt(3).Value = vbChecked Then
                        param(8) = 1
                    Else
                        param(8) = 0
                    End If
    
                    rptName = "invoice" & cmbComp.ItemData(cmbComp.ListIndex) & "_" & Office
                    If ANT Then
                        rptName = rptName & "_ANT"
                    End If
                    If AWP Then
                        rptName = rptName & "_AWP"
                    End If
                    rptName = rptName & ".rpt"
                    Call preview_report(rptName, rptTitle, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt(), Index)
                End If
            Next i
        End If
        If chkOpt(1).Value = vbChecked Then   'Itinerary
            frmTxt$ = ""
            trips$ = ""
            trips$ = pfTrips_string
            For i = 1 To lstTrip.ListItems.count
                If lstTrip.ListItems(i).Selected = True And (lstTrip.ListItems(i).subItems(12) = "Itinerary/Vouchers" Or cmbTour.ListIndex > -1) Then
                    trips$ = lstTrip.ListItems(i).Text
                    
                    captains_choice = 0
                    txtSQL$ = "SELECT count(*) as cnt FROM dbo.fit_trip_detail_supplier (nolock) WHERE dbo.fit_trip_detail_supplier.trip_id in (" & trips & ") AND package_id > 0 AND supplier_type = 0 AND brand_id = 10"
                    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                        If CInt(RECSET(0)("cnt")) > 0 Then
                            captains_choice = 1
                        End If
                    End If
                    
                    gwtravel = 0
                    If captains_choice = 0 Then
                        txtSQL$ = "SELECT count(*) as cnt FROM dbo.fit_trip_detail_supplier (nolock) WHERE dbo.fit_trip_detail_supplier.trip_id in (" & trips & ") AND package_id > 0 AND supplier_type = 0 AND brand_id = 16"
                        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                            If CInt(RECSET(0)("cnt")) > 0 Then
                                gwtravel = 1
                            End If
                        End If
                    End If
                    
                    allways = 0
                    If captains_choice = 0 And gwtravel = 0 Then
                        txtSQL$ = "SELECT count(*) as cnt FROM dbo.fit_trip_detail_supplier (nolock) WHERE dbo.fit_trip_detail_supplier.trip_id in (" & trips & ") AND package_id > 0 AND supplier_type = 0 AND brand_id = 18"
                        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                            If CInt(RECSET(0)("cnt")) > 0 Then
                                allways = 1
                            End If
                        End If
                    End If
    
                    antarcticaflights = 0
                    If captains_choice = 0 And gwtravel = 0 And allways = 0 Then
                        txtSQL$ = "SELECT count(*) as cnt FROM dbo.fit_trip_detail_supplier (nolock) WHERE dbo.fit_trip_detail_supplier.trip_id in (" & trips & ") AND package_id > 0 AND supplier_type = 0 AND brand_id = 20"
                        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                            If CInt(RECSET(0)("cnt")) > 0 Then
                                antarcticaflights = 1
                            End If
                        End If
                    End If
    
    
    '                txtSQL$ = "SELECT dbo.udf_get_pax_list(dbo.trip_header.trip_id) as pax_list, dbo.trip_header.customer_id "
    '                txtSQL$ = txtSQL$ & " FROM dbo.trip_header WHERE dbo.trip_header.trip_id = " & trips
    '                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    '    If RECSET(0)("customer_id") = 2234 Then
                    '        rptName = "itinerary_brendan.rpt"
                    '    Else
                            If captains_choice = 1 Then
                                rptName = "itinerary_cc.rpt"
                            ElseIf gwtravel = 1 Then
                                rptName = "itinerary_gw.rpt"
                            ElseIf allways = 1 Then
                                rptName = "itinerary_awp.rpt"
                            ElseIf antarcticaflights = 1 Then
                                rptName = "itinerary_ant.rpt"
                            Else
                                rptName = "itinerary.rpt"
                            End If
                    '    End If
    '                Else 'if SQL statement fails
    '                    If captains_choice = 1 Then
    '                        rptName = "itinerary_cc.rpt"
    '                    Else
    '                        rptName = "itinerary.rpt"
    '                    End If
    '                End If
                    rptTitle = "Itinerary"
                    ReDim param(2)
                    param(1) = trips$
                    param(2) = ""
                    
                    paxlist = ""
                    
                    If lstPax.ListCount > 0 Then
                        txtSQL$ = "SELECT dbo.udf_get_pax_list(dbo.trip_header.trip_id) as pax_list, dbo.trip_header.customer_id "
                        txtSQL$ = txtSQL$ & " FROM dbo.trip_header WHERE dbo.trip_header.trip_id = " & trips
                        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                            If lstPax.Selected(0) = True Then  'All pax selected
                                param(2) = ""
                            Else    'only include selected pax
                                If lstPax.selCount > 20 Then  'Personalised itinerary can only be run for a maximum of 20 pax
                                    Call MsgBox("All Passengers must be selected OR a maximum of 20 passengers can be selected.", vbExclamation, GetAppTitle)
                                    Exit Sub
                                End If
                                For j = 1 To lstPax.ListCount - 1
                                    If lstPax.Selected(j) = True Then
                                        If Len(paxlist) = 0 Then
                                            paxlist = lstPax.ItemData(j)
                                        Else
                                            paxlist = paxlist & "," & lstPax.ItemData(j)
                                        End If
                                    End If
                                Next j
                                If CStr(paxlist) = CStr(RECSET(0)("pax_list")) Then
                                    param(2) = ""
                                Else
                                    param(2) = paxlist
                                End If
                            End If
                        End If
                    End If
                    Call preview_report(rptName, rptTitle, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt(), Index)
                End If
            Next i
        End If
        If chkOpt(2).Value = vbChecked Then       'Voucher Per Person
            frmTxt$ = ""
            trips$ = ""
            trips$ = pfTrips_string
            For i = 1 To lstTrip.ListItems.count
                If lstTrip.ListItems(i).Selected = True And (lstTrip.ListItems(i).subItems(12) = "Itinerary/Vouchers" Or cmbTour.ListIndex > -1) Then
                    trips$ = lstTrip.ListItems(i).Text
                    ReDim param(1)
                    param(1) = CDbl(trips$)
                    rptTitle = "Vouchers"
                    'rptName = gRPTDIR & "voucher_res_person.rpt"
                    txtSQL$ = "SELECT dbo.trip_header.customer_id FROM dbo.trip_header WHERE dbo.trip_header.trip_id = " & trips
                    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                        If RECSET(0)("customer_id") = 2234 Then
                            rptName = "voucher_Brendan.rpt"
                        Else
                            rptName = "voucher.rpt"
                        End If
                    Else 'if SQL statement fails
                        rptName = "voucher.rpt"
                    End If
                    Call preview_report(rptName, rptTitle, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt(), Index)
                End If
            Next i
        End If
                              
    Case 2:     'send
        If lstTrip.SelectedItem Is Nothing Then Exit Sub
        For i = 1 To lstTrip.ListItems.count
            'j = 0
            If lstTrip.ListItems(i).Selected = True Then
                j = j + 1
                If j > 1 Then
                    MsgBox "You can only send one message at a time.", vbOKOnly, GetAppTitle
                    Exit Sub
                End If
            End If
        Next i

        LoadVBForm frmDocSend
        frmDocSend.Tag = pfTrips_string
        If chkOpt(0).Value = vbChecked Then
            frmDocSend.lblDoc.Caption = chkOpt(0).Caption
            frmDocSend.lblDoc.Tag = 0
            frmDocSend.btnsel(0).Tag = lstTrip.SelectedItem.ListSubItems(4)
        ElseIf chkOpt(1).Value = vbChecked Then
            frmDocSend.lblDoc.Caption = chkOpt(1).Caption
            frmDocSend.lblDoc.Tag = 1
        ElseIf chkOpt(2).Value = vbChecked Then
            frmDocSend.lblDoc.Caption = chkOpt(2).Caption
            frmDocSend.lblDoc.Tag = 2
        End If
        frmDocSend.Show vbModal
    
    Case 6: 'update
        If Not lstTrip.SelectedItem Is Nothing Then
            gDB.BeginTrans
            For j = 1 To lstTrip.ListItems.count
                If lstTrip.ListItems(j).Selected = True Then
                    txtSQL$ = "UPDATE trip_header SET status2 = '', doc_date = GETDATE() WHERE trip_id = " & mId(lstTrip.ListItems(j).Key, 2, Len(lstTrip.ListItems(j).Key))
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                End If
            Next j
            gDB.CommitTrans
            Call MsgBox("Data has been successfully saved.", vbExclamation, GetAppTitle)
            For x = chkOpt.LBound To chkOpt.UBound
                If chkOpt(x).Value = vbChecked Then
                    Call opt_Click(x)
                    Exit For
                End If
            Next x
        End If
        
    Case 8:     'close
        Unload Me
    
    End Select
    
End Sub
Private Sub Form_Activate()
    On Error Resume Next
    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If
    Loading = False
End Sub
Private Sub Form_Load()
Dim txtSQL$
    sortFlag = 1
    psOrder = "asc"
    
    lstTrip.MultiSelect = True
    cmbTour.clear
    cmbGroup.clear
    Loading = True
    txtSQL$ = "SELECT DISTINCT company_code, company_name FROM company WHERE company_code > 0 ORDER BY company_code"
    Call LoadBox(cmbComp, txtSQL$, 0)
    If gCoID > 0 Then
        Call ChooseItem(cmbComp, gCoID)
    End If
    
    lstTrip.ColumnHeaders.clear
    lstTrip.view = lvwReport
    lstTrip.ColumnHeaders.Add , , "Res #", 1000
    lstTrip.ColumnHeaders.Add , , "Tour(s)", 2000
    lstTrip.ColumnHeaders.Add , , "Lead Pax", 1700
    lstTrip.ColumnHeaders.Add , , "Depart", 1300
    lstTrip.ColumnHeaders.Add , , "", 0
    lstTrip.ColumnHeaders.Add , , "Market", 0
    lstTrip.ColumnHeaders.Add , , "Name", 1800
    lstTrip.ColumnHeaders.Add , , "Leave Country Date", 1600
    lstTrip.ColumnHeaders.Add , , "Country", 1500
    lstTrip.ColumnHeaders.Add , , "City", 1500
    lstTrip.ColumnHeaders.Add , , "E-Mail", 2000
    lstTrip.ColumnHeaders.Add , , "Fax", 1500
    lstTrip.ColumnHeaders.Add , , "Status2", 2000
          
    Call InitForm(Me)
    Call PlaceForm(Me)
    
End Sub
Private Sub Form_Resize()
    Call ResizeMe(Me)
End Sub

Private Sub lstPax_Click()
    Dim i As Integer
    If lstPax.ListIndex = 0 Then
        For i = 1 To lstPax.ListCount - 1
            lstPax.Selected(i) = False
        Next i
    Else
        lstPax.Selected(0) = False
    End If

End Sub

Private Sub lstTrip_BeforeLabelEdit(Cancel As Integer)
    Cancel = True
End Sub

Private Sub lstTrip_Click()
Dim trips$, txtSQL$
    If chkOpt(1).Value = vbChecked Then    'Itinerary
        trips$ = ""
        trips$ = pfTrips_string
        If InStr(trips$, ",") = 0 Then
            txtSQL$ = "SELECT pax_id, last_name + ', ' + first_name as pax_name FROM pax_list WHERE trip_id = " & trips$ & " ORDER BY pax_id"
            Call LoadBox_wText(lstPax, txtSQL$, 0, "All")
            lstPax.Selected(0) = True
        Else
            lstPax.clear
        End If
       
    End If
End Sub

Private Sub lstTrip_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
    If Button = vbRightButton Then
        PopupMenu mnu(1)
    End If
End Sub
Private Sub lstTrip_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
Dim strName As String
Dim dDate As Date
Dim lngItem As Long
Dim i As Integer
    'Handle User click on column header
    'User clicks on Depart Date/Leave Country Date
    If ColumnHeader.Index = 4 Or ColumnHeader.Index = 8 Then
        'sort by date col in listview does not work
        If ColumnHeader.Index = 4 Then
            sortFlag = 1
        Else
            sortFlag = 2
        End If
    
        For i = chkOpt.LBound To chkOpt.UBound
            If chkOpt(i).Value = vbChecked Then
                Call opt_Click(i)
                Exit For
            End If
        Next i
    Else
        lstTrip.Sorted = True        'Use default sorting to sort the
        lstTrip.SortKey = 0          'items in the list
        If ColumnHeader.Index < lstTrip.ColumnHeaders.count Then
            lstTrip.SortKey = ColumnHeader.SubItemIndex
        End If
        If lstTrip.SortOrder = lvwAscending Then
            lstTrip.SortOrder = lvwDescending
        Else
            lstTrip.SortOrder = lvwAscending
        End If
    End If
    
End Sub

Private Sub opt_Click(Index As Integer)
'Dim txtSQL$
'Dim i As Integer
'    lstTrip.ListItems.clear
'    lstTrip.Sorted = False
'    If Index = 0 Then
'        txtSQL$ = "SELECT trip_id, dbo.udf_gettourcodes(trip_id) as tourcodes, group_name, start_date, name, leave_date, trip_header_view1.city, trip_header_view1.e_mail, trip_header_view1.fax, trip_header_view1.market_code, market FROM trip_header_view1 WHERE status2 = 'I' AND trip_header_view1.company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND trip_header_view1.office_id = " & cmbOff.ItemData(cmbOff.ListIndex)
'    ElseIf Index = 3 Then
'        txtSQL$ = "SELECT trip_id, dbo.udf_gettourcodes(trip_id) as tourcodes, group_name, start_date, name, leave_date, trip_header_view1.city, trip_header_view1.e_mail, trip_header_view1.fax, trip_header_view1.market_code, market FROM trip_header_view1 WHERE status2 = 'CI' AND trip_header_view1.company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND trip_header_view1.office_id = " & cmbOff.ItemData(cmbOff.ListIndex)
'    ElseIf Index = 4 Then
'        txtSQL$ = "SELECT trip_id, dbo.udf_gettourcodes(trip_id) as tourcodes, group_name, start_date, name, leave_date, trip_header_view1.city, trip_header_view1.e_mail, trip_header_view1.fax, trip_header_view1.market_code, market FROM trip_header_view1 WHERE status2 = 'COUP' AND trip_header_view1.company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND trip_header_view1.office_id = " & cmbOff.ItemData(cmbOff.ListIndex)
'    Else
'        txtSQL$ = "SELECT trip_id, dbo.udf_gettourcodes(trip_id) as tourcodes, group_name, start_date, name, leave_date, trip_header_view1.city, trip_header_view1.e_mail, trip_header_view1.fax, trip_header_view1.market_code, market FROM trip_header_view1 WHERE status2 = 'D' AND trip_header_view1.company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND trip_header_view1.office_id = " & cmbOff.ItemData(cmbOff.ListIndex)
'    End If
'
'    If sortFlag = 1 Or sortFlag = 2 Then
'        If psOrder = "Asc" Then
'            psOrder = "desc"
'        Else
'            psOrder = "Asc"
'        End If
'        If sortFlag = 1 Then
'            txtSQL$ = txtSQL & " ORDER BY trip_header_view1.start_date " & psOrder & ""
'        Else
'            txtSQL$ = txtSQL & " ORDER BY trip_header_view1.leave_date " & psOrder & ""
'        End If
'        sortFlag = 0
'    Else
'        txtSQL$ = txtSQL & " ORDER BY trip_header_view1.start_date ASC"
'    End If
'    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
'        Do Until RECSET(0).EOF
'            i = i + 1
'            lstTrip.ListItems.Add , "t" & RECSET(0)("trip_id"), RECSET(0)("trip_id")
'            lstTrip.ListItems(lstTrip.ListItems.count).subItems(1) = RECSET(0)("tourcodes") & ""
'            lstTrip.ListItems(lstTrip.ListItems.count).subItems(2) = RECSET(0)("group_name") & ""
'            lstTrip.ListItems(lstTrip.ListItems.count).subItems(3) = Format(RECSET(0)("start_date"), gDateFmt)
'            lstTrip.ListItems(lstTrip.ListItems.count).subItems(4) = RECSET(0)("market_code")
'            lstTrip.ListItems(lstTrip.ListItems.count).subItems(5) = RECSET(0)("market")
'            If Not vb6IsNull(RECSET(0)("name")) Then
'                lstTrip.ListItems(lstTrip.ListItems.count).subItems(6) = RECSET(0)("name")
'            Else
'                lstTrip.ListItems(lstTrip.ListItems.count).subItems(6) = ""
'            End If
'            lstTrip.ListItems(lstTrip.ListItems.count).subItems(7) = RECSET(0)("leave_date") & ""
'            lstTrip.ListItems(lstTrip.ListItems.count).subItems(8) = RECSET(0)("city") & ""
'            lstTrip.ListItems(lstTrip.ListItems.count).subItems(9) = RECSET(0)("e_mail") & ""
'            lstTrip.ListItems(lstTrip.ListItems.count).subItems(10) = RECSET(0)("fax") & ""
'            RECSET(0).MoveNext
'        Loop
'    End If
'    lstTrip.SelectedItem = Nothing
'
'    If Index = 1 Then   'Itinerary
'        'Select the first item if the option selected is Itinerary
'        If lstTrip.ListItems.count > 0 Then
'            fmePax.Visible = True
'            lstTrip.ListItems(1).Selected = True
'            If chkopt(1).Value = True Then
'                Call lstTrip_Click
'            End If
'        Else
'            fmePax.Visible = False
'        End If
'    Else
'        fmePax.Visible = False
'    End If
'
End Sub

Private Sub optmnu_Click(Index As Integer)
Dim txtSQL$
Dim rcds$
Dim trips$
Dim i       As Integer
Dim cib     As New clsInputBox
Dim m       As VbMsgBoxResult

    Select Case Index
    Case 0:     'Add Reservation to queue
        With cib
            .BoxCaption = "Add to Queue"
            .BoxPromptText = "Please Enter a Reservation Number:"
            .BoxDataType = ibxLongInteger
            .InputBoxValue "", rcds$, m
        End With
        If m <> vbCancel Then
            txtSQL$ = "SELECT trip_id FROM trip_header WHERE trip_id = " & rcds$ & " AND company_code = " & cmbComp.ItemData(cmbComp.ListIndex)
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                If chkOpt(0).Value = vbChecked Then  'invoice
                    txtSQL$ = "UPDATE trip_header SET status2 = 'I' WHERE trip_id = " & rcds$
                ElseIf chkOpt(1).Value = vbChecked Or chkOpt(2).Value = vbChecked Then
                    txtSQL$ = "UPDATE trip_header SET status2 = 'D' WHERE trip_id = " & rcds$
                Else
                    Call MsgBox("You must select at least one document type prior to adding a reservation to queue.", vbOKOnly, "Notice")
                    Exit Sub
                End If
              
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then Exit Sub
            Else
                Call MsgBox("Reservation Number Does Not Exist for this Company.", vbExclamation, GetAppTitle)
            End If
        End If
        For i = chkOpt.LBound To chkOpt.UBound
            If chkOpt(i).Value = vbChecked Then
                Call opt_Click(i)
                Exit For
            End If
        Next i
        
    Case 1:     'remove
        If lstTrip.SelectedItem Is Nothing Then Exit Sub
        If lstTrip.ListItems.count <= 0 Then Exit Sub
        
        trips$ = pfTrips_string
        If MsgBox("Are you sure you want to remove Reservation # " & trips$ & " from the Queue?", vbYesNo, "Remove from Queue") = vbYes Then
            txtSQL$ = "UPDATE trip_header SET status2 = '' WHERE trip_id IN (" & trips$ & ")"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then Exit Sub
        End If
        
        Call cmdSearch_Click
        
'        For i = chkOpt.LBound To chkOpt.UBound
'            If chkOpt(i).Value = vbChecked Then
'                Call opt_Click(i)
'                Exit For
'            End If
'        Next i
    Case 3:     'Select ALL
        For i = 1 To lstTrip.ListItems.count
            lstTrip.ListItems(i).Selected = True
        Next i
        
    End Select
   
End Sub
Private Function pfTrips_string() As String
'-------------------------------------------------------------------
'function pfTrips_string returns string which is a comma delimitid
'concatination of multiple or single trip_id's  selected in lstTrip
'Created: Apr 19 2001 IV
'-------------------------------------------------------------------
Dim i As Integer
Dim j As Integer
    
    j = 0
    For i = 1 To lstTrip.ListItems.count
        If lstTrip.ListItems(i).Selected = True And j = 0 Then
            j = 1
            pfTrips_string = mId(lstTrip.ListItems(i).Key, 2, Len(lstTrip.ListItems(i).Key))
        ElseIf lstTrip.ListItems(i).Selected = True Then
            j = 1
            pfTrips_string = pfTrips_string & ", " & mId(lstTrip.ListItems(i).Key, 2, Len(lstTrip.ListItems(i).Key))
        End If
    Next i

End Function

Public Sub preview_report(rptName As String, rptTitle As String, frmTxt As String, param() As String, sort() As String, frmGrpTxt As String, subfrmTxt() As String, Index As Integer)
Dim rptName2 As String
Dim txtSQL$
Dim Printer As String, Driver As String, Port As String
Dim Orientation As Integer, Source As Integer
Dim citrix As String

    rptName2 = gRPTDIR & rptName
    txtSQL$ = "SELECT ptrName, ptrDriver, ptrPort, ptrOrient, ptrSource FROM auto_rpt, users, lookup WHERE rpt_name = id and description = '" & rptName & "' AND auto_rpt.office_id = users.office_id and auto_rpt.department_id = users.department_id AND users.usr_id = '" & FixQuote(gUSRID) & "'"
    If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
        Printer = ""
        If Len(Environ("clientname")) <> 0 Then
            Printer = "Client\" & Environ("clientname") & "#\"
        End If
        Printer = Printer & RECSET(1)("ptrName")
        Driver = RECSET(1)("ptrDriver")
        Port = RECSET(1)("ptrPort")
        Orientation = RECSET(1)("ptrOrient") 'Portrait
        Source = RECSET(1)("ptrSource") 'Middle Tray
        Call ViewReport(rptTitle, rptName2, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt(), Printer, Driver, Port, Orientation, Source, Index)
    Else
        Call ViewReport(rptTitle, rptName2, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt(), "", "", "", "", "", Index)
    End If

End Sub
