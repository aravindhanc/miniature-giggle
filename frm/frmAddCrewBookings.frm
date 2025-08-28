VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAddCrewBookings 
   Caption         =   "Add Crew/Generic Bookings"
   ClientHeight    =   9360
   ClientLeft      =   60
   ClientTop       =   945
   ClientWidth     =   11910
   LinkTopic       =   "Form1"
   ScaleHeight     =   7485
   ScaleMode       =   0  'User
   ScaleWidth      =   9113.453
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkReportFlag 
      Caption         =   "Predisplay Potential Package(s)/Departure Dates"
      Height          =   375
      Left            =   2280
      TabIndex        =   16
      Top             =   8880
      Width           =   4335
   End
   Begin VB.CommandButton cmdProcess 
      Caption         =   "Create Bookings"
      Height          =   375
      Left            =   7200
      TabIndex        =   10
      Top             =   8880
      Width           =   1935
   End
   Begin VB.Frame Frame1 
      Height          =   5775
      Left            =   120
      TabIndex        =   12
      Top             =   120
      Width           =   11655
      Begin VB.TextBox txtPax 
         Height          =   285
         Left            =   10440
         MaxLength       =   2
         TabIndex        =   9
         Text            =   "1"
         Top             =   3600
         Width           =   495
      End
      Begin VB.ListBox lstGeneralRequests 
         Height          =   2085
         Left            =   6840
         Style           =   1  'Checkbox
         TabIndex        =   8
         Top             =   3600
         Width           =   2895
      End
      Begin VB.ListBox lstHotelRequests 
         Height          =   2085
         Left            =   2160
         Style           =   1  'Checkbox
         TabIndex        =   7
         Top             =   3600
         Width           =   2895
      End
      Begin VB.TextBox txtGeneralComments 
         Height          =   285
         Left            =   2160
         MaxLength       =   255
         TabIndex        =   6
         Top             =   3240
         Width           =   9375
      End
      Begin VB.TextBox txtHotelComments 
         Height          =   285
         Left            =   2160
         MaxLength       =   255
         TabIndex        =   5
         Top             =   2880
         Width           =   9375
      End
      Begin VB.TextBox txtFirstName 
         Height          =   285
         Left            =   2160
         MaxLength       =   30
         TabIndex        =   4
         Top             =   2520
         Width           =   3015
      End
      Begin VB.TextBox txtLastName 
         Height          =   285
         Left            =   2160
         MaxLength       =   30
         TabIndex        =   3
         Top             =   2160
         Width           =   3015
      End
      Begin VB.CommandButton cmdCustomer 
         Caption         =   "..."
         Height          =   255
         Left            =   5280
         TabIndex        =   2
         Top             =   1800
         Width           =   375
      End
      Begin VB.TextBox txtCustomer 
         Enabled         =   0   'False
         Height          =   285
         Left            =   960
         TabIndex        =   1
         Tag             =   "0"
         Top             =   1800
         Width           =   4215
      End
      Begin VB.ListBox lstMode 
         Height          =   1425
         Left            =   120
         TabIndex        =   0
         Top             =   240
         Width           =   5535
      End
      Begin VB.TextBox txtRules 
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         Height          =   2415
         Index           =   0
         Left            =   6000
         MultiLine       =   -1  'True
         TabIndex        =   33
         TabStop         =   0   'False
         Text            =   "frmAddCrewBookings.frx":0000
         Top             =   240
         Width           =   5415
      End
      Begin VB.TextBox txtRules 
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         Height          =   2415
         Index           =   1
         Left            =   6000
         MultiLine       =   -1  'True
         TabIndex        =   38
         TabStop         =   0   'False
         Text            =   "frmAddCrewBookings.frx":0215
         Top             =   240
         Width           =   5415
      End
      Begin VB.Label Label16 
         Caption         =   "#Pax :"
         Height          =   255
         Left            =   9840
         TabIndex        =   46
         Top             =   3600
         Width           =   495
      End
      Begin VB.Label Label12 
         Caption         =   "General Requests :"
         Height          =   255
         Left            =   5280
         TabIndex        =   37
         Top             =   3600
         Width           =   1455
      End
      Begin VB.Label Label11 
         Caption         =   "Hotel Requests :"
         Height          =   255
         Left            =   600
         TabIndex        =   36
         Top             =   3600
         Width           =   1335
      End
      Begin VB.Label Label10 
         Caption         =   "General Comments :"
         Height          =   255
         Left            =   120
         TabIndex        =   35
         Top             =   3240
         Width           =   1695
      End
      Begin VB.Label Label9 
         Caption         =   "Additional Hotel Requests :"
         Height          =   255
         Left            =   120
         TabIndex        =   34
         Top             =   2880
         Width           =   1935
      End
      Begin VB.Label Label7 
         Caption         =   "Passenger First Name :"
         Height          =   255
         Left            =   120
         TabIndex        =   15
         Top             =   2520
         Width           =   1695
      End
      Begin VB.Label Label6 
         Caption         =   "Passenger Last Name :"
         Height          =   255
         Left            =   120
         TabIndex        =   14
         Top             =   2160
         Width           =   1695
      End
      Begin VB.Label Label5 
         Caption         =   "Customer :"
         Height          =   255
         Left            =   120
         TabIndex        =   13
         Top             =   1830
         Width           =   855
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "Exit"
      Height          =   375
      Left            =   10080
      TabIndex        =   11
      Top             =   8880
      Width           =   1335
   End
   Begin VB.Frame fme 
      Height          =   2655
      Index           =   0
      Left            =   120
      TabIndex        =   17
      Top             =   6000
      Width           =   11655
      Begin VB.CheckBox chkPastDates 
         Caption         =   "Include Past Tour Series"
         Height          =   375
         Left            =   5520
         TabIndex        =   50
         Top             =   360
         Width           =   2055
      End
      Begin VB.ComboBox cmbTour 
         Height          =   315
         Left            =   2040
         TabIndex        =   19
         Text            =   "cmbTour"
         Top             =   360
         Width           =   3135
      End
      Begin VB.ComboBox cmbGroup 
         Height          =   315
         Left            =   2040
         TabIndex        =   18
         Text            =   "cmbGroup"
         Top             =   840
         Width           =   3135
      End
      Begin VB.Label Label1 
         Caption         =   "Tour :"
         Height          =   255
         Left            =   1200
         TabIndex        =   21
         Top             =   420
         Width           =   495
      End
      Begin VB.Label Label2 
         Caption         =   "Group :"
         Height          =   255
         Left            =   1200
         TabIndex        =   20
         Top             =   900
         Width           =   735
      End
   End
   Begin VB.Frame fme 
      Height          =   2655
      Index           =   1
      Left            =   120
      TabIndex        =   22
      Top             =   6000
      Width           =   11655
      Begin VB.CommandButton cmdPackage 
         Caption         =   "Add"
         Height          =   315
         Index           =   0
         Left            =   9360
         TabIndex        =   25
         Top             =   240
         Width           =   885
      End
      Begin VB.CommandButton cmdPackage 
         Caption         =   "Delete"
         Height          =   315
         Index           =   1
         Left            =   10440
         TabIndex        =   24
         Top             =   240
         Width           =   885
      End
      Begin VB.ComboBox cmbPackage 
         Height          =   315
         Left            =   990
         TabIndex        =   23
         Top             =   240
         Width           =   8310
      End
      Begin MSFlexGridLib.MSFlexGrid grdPackage 
         Height          =   1980
         Left            =   120
         TabIndex        =   26
         Top             =   600
         Width           =   11220
         _ExtentX        =   19791
         _ExtentY        =   3493
         _Version        =   393216
         Cols            =   3
         SelectionMode   =   1
      End
      Begin VB.Label Label8 
         Caption         =   "Package :"
         Height          =   255
         Left            =   120
         TabIndex        =   27
         Top             =   300
         Width           =   735
      End
   End
   Begin VB.Frame fme 
      Height          =   2655
      Index           =   3
      Left            =   120
      TabIndex        =   39
      Top             =   6000
      Width           =   11655
      Begin VB.ComboBox cmbAnyPackage 
         Height          =   315
         Left            =   990
         TabIndex        =   42
         Top             =   240
         Width           =   8310
      End
      Begin VB.CommandButton cmdAnyPackage 
         Caption         =   "Delete"
         Height          =   315
         Index           =   1
         Left            =   10440
         TabIndex        =   45
         Top             =   240
         Width           =   885
      End
      Begin VB.CommandButton cmdAnyPackage 
         Caption         =   "Add"
         Height          =   315
         Index           =   0
         Left            =   9360
         TabIndex        =   44
         Top             =   240
         Width           =   885
      End
      Begin MSComCtl2.DTPicker dtAnyStartDate 
         Height          =   300
         Left            =   1080
         TabIndex        =   48
         Top             =   2280
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   529
         _Version        =   393216
         Format          =   49872897
         CurrentDate     =   40136
      End
      Begin MSComCtl2.DTPicker dtAnyEndDate 
         Height          =   300
         Left            =   3960
         TabIndex        =   49
         Top             =   2280
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   529
         _Version        =   393216
         Format          =   49872897
         CurrentDate     =   40136
      End
      Begin MSFlexGridLib.MSFlexGrid grdAnyPackage 
         Height          =   1620
         Left            =   120
         TabIndex        =   47
         Top             =   600
         Width           =   11220
         _ExtentX        =   19791
         _ExtentY        =   2858
         _Version        =   393216
         Cols            =   3
         SelectionMode   =   1
      End
      Begin VB.Label Label15 
         Caption         =   "Package :"
         Height          =   255
         Left            =   120
         TabIndex        =   43
         Top             =   300
         Width           =   735
      End
      Begin VB.Label Label14 
         Caption         =   "End Date :"
         Height          =   255
         Left            =   3000
         TabIndex        =   41
         Top             =   2303
         Width           =   855
      End
      Begin VB.Label Label13 
         Caption         =   "Start Date :"
         Height          =   255
         Left            =   120
         TabIndex        =   40
         Top             =   2303
         Width           =   855
      End
   End
   Begin VB.Frame fme 
      Height          =   2655
      Index           =   2
      Left            =   120
      TabIndex        =   28
      Top             =   6000
      Width           =   11655
      Begin MSComCtl2.DTPicker dtStartDate 
         Height          =   300
         Left            =   2160
         TabIndex        =   29
         Top             =   360
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   529
         _Version        =   393216
         Format          =   49872897
         CurrentDate     =   40136
      End
      Begin MSComCtl2.DTPicker dtEndDate 
         Height          =   300
         Left            =   2160
         TabIndex        =   30
         Top             =   840
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   529
         _Version        =   393216
         Format          =   49872897
         CurrentDate     =   40136
      End
      Begin VB.Label Label3 
         Caption         =   "Start Date :"
         Height          =   255
         Left            =   960
         TabIndex        =   32
         Top             =   405
         Width           =   975
      End
      Begin VB.Label Label4 
         Caption         =   "End Date :"
         Height          =   255
         Left            =   960
         TabIndex        =   31
         Top             =   840
         Width           =   855
      End
   End
End
Attribute VB_Name = "frmAddCrewBookings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' dc-mod #1541 2013-08-15 Tour Series reports, default to current season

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

Private Sub chkReportFlag_Click()
    If chkReportFlag.Value = vbChecked Then
        cmdProcess.Caption = "Print"
    ElseIf chkReportFlag.Value = vbUnchecked Then
        cmdProcess.Caption = "Create Bookings"
    End If
End Sub

Private Sub cmbAnyPackage_KeyPress(KeyAscii As Integer)
Dim txtSQL$

    If KeyAscii = vbKeyReturn Then
        
        If Len(Trim(cmbAnyPackage.Text)) <= 0 Then Exit Sub
        
        If IsNumeric(cmbAnyPackage.Text) = True Then
            txtSQL = "SELECT package_id, pckg_description FROM dbo.package_header (nolock) WHERE package_id = " & Val(cmbAnyPackage.Text) & " AND status1 in ('S', 'P') ORDER BY pckg_description"
        Else
            txtSQL = "SELECT package_id, pckg_description FROM dbo.package_header (nolock) WHERE pckg_description like '" & Trim(FixQuote(cmbAnyPackage.Text)) & "%' AND status1 in ('S', 'P') ORDER BY pckg_description"
        End If
        If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
            Do Until RECSET(0).EOF
                cmbAnyPackage.AddItem RECSET(0)("package_id") & " - " & RECSET(0)("pckg_description")
                cmbAnyPackage.ItemData(cmbAnyPackage.NewIndex) = RECSET(0)("package_id")
                RECSET(0).MoveNext
            Loop
        End If
        cmbAnyPackage.listIndex = cmbAnyPackage.NewIndex
    End If

End Sub

Private Sub cmbAnyPackage_LostFocus()
Dim txtSQL$
    If Loading Then Exit Sub
    
    If cmbAnyPackage.listIndex >= 0 Then Exit Sub
    
    If Len(Trim(cmbAnyPackage.Text)) <= 0 Then Exit Sub
    
    If IsNumeric(cmbAnyPackage.Text) = True Then
        txtSQL = "SELECT package_id, pckg_description FROM dbo.package_header (nolock) WHERE package_id = " & Val(cmbAnyPackage.Text) & " AND status1 in ('S', 'P') ORDER BY pckg_description"
    Else
        txtSQL = "SELECT package_id, pckg_description FROM dbo.package_header (nolock) WHERE pckg_description like '" & Trim(FixQuote(cmbAnyPackage.Text)) & "%' AND status1 in ('S', 'P') ORDER BY pckg_description"
    End If
    cmbAnyPackage.clear
    If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
        Do Until RECSET(0).EOF
            cmbAnyPackage.AddItem RECSET(0)("package_id") & " - " & RECSET(0)("pckg_description")
            cmbAnyPackage.ItemData(cmbAnyPackage.NewIndex) = RECSET(0)("package_id")
            RECSET(0).MoveNext
        Loop
        cmbAnyPackage.listIndex = cmbAnyPackage.NewIndex
    End If
End Sub

Private Sub cmbPackage_LostFocus()
Dim txtSQL$
    If Loading Then Exit Sub
    
    If cmbPackage.listIndex >= 0 Then Exit Sub
    
    If Len(Trim(cmbPackage.Text)) <= 0 Then Exit Sub
    
    If IsNumeric(cmbPackage.Text) = True Then
        txtSQL = "SELECT package_id, pckg_description FROM dbo.package_header (nolock) WHERE package_id = " & Val(cmbPackage.Text) & " AND status1 in ('S', 'P') ORDER BY pckg_description"
    Else
        txtSQL = "SELECT package_id, pckg_description FROM dbo.package_header (nolock) WHERE pckg_description like '" & Trim(FixQuote(cmbPackage.Text)) & "%' AND status1 in ('S', 'P') ORDER BY pckg_description"
    End If
    cmbPackage.clear
    If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
        Do Until RECSET(0).EOF
            cmbPackage.AddItem RECSET(0)("package_id") & " - " & RECSET(0)("pckg_description")
            cmbPackage.ItemData(cmbPackage.NewIndex) = RECSET(0)("package_id")
            RECSET(0).MoveNext
        Loop
        cmbPackage.listIndex = cmbPackage.NewIndex
    End If

End Sub

Private Sub cmdAnyPackage_Click(Index As Integer)
Dim i As Integer

    Select Case Index
    Case 0:     'Add
    
        If cmbAnyPackage.listIndex < 0 Then
            Call MsgBox("Please select a package.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        If cmbAnyPackage.ItemData(cmbAnyPackage.listIndex) > 0 Then
            For i = 2 To grdAnyPackage.Rows - 1
                If grdAnyPackage.TextMatrix(i, 1) = cmbAnyPackage.ItemData(cmbAnyPackage.listIndex) Then
                    Call MsgBox("Package is already selected in the list.", vbInformation, GetAppTitle)
                    Exit Sub
                End If
            Next i
            grdAnyPackage.AddItem ("" & vbTab & cmbAnyPackage.ItemData(cmbAnyPackage.listIndex) & vbTab & Trim(mId(cmbAnyPackage.List(cmbAnyPackage.listIndex), InStr(cmbAnyPackage.List(cmbAnyPackage.listIndex), "-") + 2)) & vbTab & "")
        End If
    Case 1:     'Remove
        For i = Max(grdAnyPackage.row, grdAnyPackage.rowsel) To Min(grdAnyPackage.row, grdAnyPackage.rowsel) Step -1
            grdAnyPackage.row = i
            If grdAnyPackage.row > grdAnyPackage.FixedRows Then
                grdAnyPackage.RemoveItem (grdAnyPackage.row)
            End If
        Next i
    End Select
End Sub

Private Sub cmdCustomer_Click()
    gCHANGE = False
    LoadVBForm frmFindRef
    frmFindRef.optRef(1).enabled = False
    frmFindRef.Show vbModal
    If gCHANGE Then
        txtCustomer.Tag = Val(frmFindRef.Tag)
        txtCustomer.Text = Trim$(frmFindRef.txtItem(0).Text)
        Unload frmFindRef
        Set frmFindRef = Nothing
    End If
End Sub

Private Sub cmdExit_Click()
    Unload Me
End Sub


Private Sub cmbPackage_KeyPress(KeyAscii As Integer)
Dim txtSQL$

    If KeyAscii = vbKeyReturn Then
        
        If Len(Trim(cmbPackage.Text)) <= 0 Then Exit Sub
        
        If IsNumeric(cmbPackage.Text) = True Then
            txtSQL = "SELECT package_id, pckg_description FROM dbo.package_header (nolock) WHERE package_id = " & Val(cmbPackage.Text) & " AND status1 in ('S', 'P') ORDER BY pckg_description"
        Else
            txtSQL = "SELECT package_id, pckg_description FROM dbo.package_header (nolock) WHERE pckg_description like '" & Trim(FixQuote(cmbPackage.Text)) & "%' AND status1 in ('S', 'P') ORDER BY pckg_description"
        End If
        If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
            Do Until RECSET(0).EOF
                cmbPackage.AddItem RECSET(0)("package_id") & " - " & RECSET(0)("pckg_description")
                cmbPackage.ItemData(cmbPackage.NewIndex) = RECSET(0)("package_id")
                RECSET(0).MoveNext
            Loop
        End If
        cmbPackage.listIndex = cmbPackage.NewIndex
    End If

End Sub

Private Sub cmdPackage_Click(Index As Integer)
Dim i As Integer

    Select Case Index
    Case 0:     'Add
    
        If cmbPackage.listIndex < 0 Then
            Call MsgBox("Please select a package.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        If cmbPackage.ItemData(cmbPackage.listIndex) > 0 Then
            For i = 2 To grdPackage.Rows - 1
                If grdPackage.TextMatrix(i, 1) = cmbPackage.ItemData(cmbPackage.listIndex) Then
                    Call MsgBox("Package is already selected in the list.", vbInformation, GetAppTitle)
                    Exit Sub
                End If
            Next i
            grdPackage.AddItem ("" & vbTab & cmbPackage.ItemData(cmbPackage.listIndex) & vbTab & Trim(mId(cmbPackage.List(cmbPackage.listIndex), InStr(cmbPackage.List(cmbPackage.listIndex), "-") + 2)) & vbTab & "")
        End If
    Case 1:     'Remove
        For i = Max(grdPackage.row, grdPackage.rowsel) To Min(grdPackage.row, grdPackage.rowsel) Step -1
            grdPackage.row = i
            If grdPackage.row > grdPackage.FixedRows Then
                grdPackage.RemoveItem (grdPackage.row)
            End If
        Next i
    End Select

End Sub

Private Sub cmdProcess_Click()
Dim txtSQL$
Dim i As Integer
Dim hotel_requests As String
Dim general_requests As String
Dim hotel_comments As String
Dim general_comments As String
   
    'Validate a list option is selected
    If lstMode.selCount <= 0 Then
        Call MsgBox("Please select an option from the list.", vbExclamation, GetAppTitle)
        Exit Sub
    End If

    If chkReportFlag.Value = vbUnchecked Then

        'Validate customer
        If txtCustomer.Text = "" Then
            Call MsgBox("Please select a customer.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        'Validate passenger last name
        If txtLastName.Text = "" Then
            Call MsgBox("Please enter the passengers last name.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        'Validate passenger first name
        If txtFirstName.Text = "" Then
            Call MsgBox("Please enter the passengers first name.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
    
        'Convert last and first name to proper case
        txtLastName = StrConv(txtLastName, vbProperCase)
        txtFirstName = StrConv(txtFirstName, vbProperCase)
           
        'Determine Hotel Requests type selection criteria
        hotel_requests = ""
        For i = 0 To lstHotelRequests.ListCount - 1
            If lstHotelRequests.Selected(i) = True Then
                If Len(hotel_requests) = 0 Then
                    hotel_requests = lstHotelRequests.ItemData(i)
                Else
                    hotel_requests = hotel_requests & "," & lstHotelRequests.ItemData(i)
                End If
            End If
        Next i
        
        'Determine General Requests type selection criteria
        general_requests = ""
        For i = 0 To lstGeneralRequests.ListCount - 1
            If lstGeneralRequests.Selected(i) = True Then
                If Len(general_requests) = 0 Then
                    general_requests = lstGeneralRequests.ItemData(i)
                Else
                    general_requests = general_requests & "," & lstGeneralRequests.ItemData(i)
                End If
            End If
        Next i
    End If
    
    If Trim(txtPax.Text) = "" Then
        Call MsgBox("Please enter pax number.", vbExclamation, GetAppTitle)
        Exit Sub
    ElseIf CInt(Trim(txtPax.Text)) <= 0 Then
        Call MsgBox("Please enter pax number.", vbExclamation, GetAppTitle)
        Exit Sub
    End If
    
    If lstMode.listIndex = 0 Then
        'Validate Tour#
        If cmbTour.ListCount <= 0 Then
            Call MsgBox("Please select a Tour#.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        txtSQL$ = "exec dbo.usp_mass_insert_crew_bookings 1, '" & FixQuote(gUSRID) & "', " & cmbTour.ItemData(cmbTour.listIndex) & ", 0, '', '', '', " & chkReportFlag.Value & ", " & txtCustomer.Tag & ", '" & FixQuote(Trim(txtLastName)) & "', '" & FixQuote(Trim(txtFirstName)) & "', '" & FixQuote(Trim(txtHotelComments)) & "', '" & FixQuote(Trim(txtGeneralComments)) & "', '" & hotel_requests & "', '" & general_requests & "', " & CInt(Trim(txtPax.Text))
    ElseIf lstMode.listIndex = 1 Then
        'Validate Tour#
        If cmbTour.ListCount <= 0 Then
            Call MsgBox("Please select a Tour#.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        'Validate Group#
        If cmbGroup.ListCount <= 0 Then
            Call MsgBox("Please select a Group#.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        txtSQL$ = "exec dbo.usp_mass_insert_crew_bookings 2, '" & FixQuote(gUSRID) & "', " & cmbTour.ItemData(cmbTour.listIndex) & ", " & cmbGroup.ItemData(cmbGroup.listIndex) & ", '', '', '', " & chkReportFlag.Value & ", " & txtCustomer.Tag & ", '" & FixQuote(Trim(txtLastName)) & "', '" & FixQuote(Trim(txtFirstName)) & "', '" & FixQuote(Trim(txtHotelComments)) & "', '" & FixQuote(Trim(txtGeneralComments)) & "', '" & hotel_requests & "', '" & general_requests & "', " & CInt(Trim(txtPax.Text))
    ElseIf lstMode.listIndex = 2 Then
        'Validate package selection
        packages = ""
        For i = 2 To grdPackage.Rows - 1
            If i = 2 Then
                packages = grdPackage.TextMatrix(i, 1)
            Else
                packages = packages & "," & grdPackage.TextMatrix(i, 1)
            End If
        Next i
        If packages = "" Then
            Call MsgBox("Please select a package(s).", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        txtSQL$ = "exec dbo.usp_mass_insert_crew_bookings 3, '" & FixQuote(gUSRID) & "', '', '', '" & packages & "', '', '', " & chkReportFlag.Value & ", " & txtCustomer.Tag & ", '" & FixQuote(Trim(txtLastName)) & "', '" & FixQuote(Trim(txtFirstName)) & "', '" & FixQuote(Trim(txtHotelComments)) & "', '" & FixQuote(Trim(txtGeneralComments)) & "', '" & hotel_requests & "', '" & general_requests & "', " & CInt(Trim(txtPax.Text))
    ElseIf lstMode.listIndex = 3 Then
        'Validate package selection
        packages = ""
        For i = 2 To grdAnyPackage.Rows - 1
            If i = 2 Then
                packages = grdAnyPackage.TextMatrix(i, 1)
            Else
                packages = packages & "," & grdAnyPackage.TextMatrix(i, 1)
            End If
        Next i
        If packages = "" Then
            Call MsgBox("Please select a package(s).", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        'Validate Start and End Dates
        If dtAnyStartDate.Value > dtAnyEndDate.Value Then
            Call MsgBox("Please enter a valid date range.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        txtSQL$ = "exec dbo.usp_mass_insert_crew_bookings 4, '" & FixQuote(gUSRID) & "', 0, 0, '" & packages & "', '" & dtAnyStartDate.Value & "', '" & dtAnyEndDate.Value & "', " & chkReportFlag.Value & ", " & txtCustomer.Tag & ", '" & FixQuote(Trim(txtLastName)) & "', '" & FixQuote(Trim(txtFirstName)) & "', '" & FixQuote(Trim(txtHotelComments)) & "', '" & FixQuote(Trim(txtGeneralComments)) & "', '" & hotel_requests & "', '" & general_requests & "', " & CInt(Trim(txtPax.Text))
    End If

    If chkReportFlag.Value = vbUnchecked Then
        If MsgBox("Are you sure you want to create these new bookings?", vbYesNo, "Confirm") = vbNo Then Exit Sub
    End If

    SetMousePointer vb6Hourglass

    If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
        Call ExportToExcel(RECSET(0))
    Else
        SetMousePointer vb6Default
        Call MsgBox("No Packages can be found for this criteria.", vbExclamation, GetAppTitle)
    End If

    SetMousePointer vb6Default

End Sub

Private Sub dtAnyStartDate_Change()
    dtAnyEndDate.Value = Format(dtAnyStartDate.Value, gDateFmt)
End Sub

Private Sub dtStartDate_Change()
    dtEndDate.Value = Format(dtStartDate.Value, gDateFmt)
End Sub

Private Sub Form_Initialize()

    Call InitForm(Me)
    
End Sub

Private Sub Form_Load()
Dim txtSQL$

    Loading = True

    lstMode.AddItem "Crew packages for a Tour#", 0
    lstMode.AddItem "Crew packages for a Tour# and Group#", 1
    lstMode.AddItem "Crew packages for all departure dates", 2
    lstMode.AddItem "Any package(s) between a departure date range (Non Tour Series Related)", 3

    'Load Hotel Requests
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'HOTEL REQUESTS' AND id > 0 AND id NOT IN (18, 19, 20) ORDER BY id"
    Call LoadBox(lstHotelRequests, txtSQL, 0)

    'Load General Requests
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'GENERAL REQUESTS' AND id > 0 AND id NOT IN (0, 3, 7, 8, 9, 10, 11) ORDER BY id"
    Call LoadBox(lstGeneralRequests, txtSQL, 0)

    txtRules(0).Visible = True
    txtRules(1).Visible = False
    
    fme(0).Visible = False
    fme(1).Visible = False
    fme(2).Visible = False
    fme(3).Visible = False

    cmbTour.clear
    cmbGroup.clear
    
    grdPackage.Cols = 3
    grdPackage.Rows = 2
    grdPackage.ColWidth(0) = 0
    grdPackage.ColWidth(1) = 1000
    grdPackage.ColWidth(2) = 7500
    grdPackage.RowHeight(1) = 0    'Always need one non fixed row in grid
    Call CLEARGrid(grdPackage, "ID" & vbTab & "Package Name")
    
    grdAnyPackage.Cols = 3
    grdAnyPackage.Rows = 2
    grdAnyPackage.ColWidth(0) = 0
    grdAnyPackage.ColWidth(1) = 1000
    grdAnyPackage.ColWidth(2) = 7500
    grdAnyPackage.RowHeight(1) = 0    'Always need one non fixed row in grid
    Call CLEARGrid(grdAnyPackage, "ID" & vbTab & "Package Name")
    
    dtStartDate.Format = dtpCustom
    dtStartDate.CustomFormat = gDateFmt
    dtStartDate.Value = Format(Now, gDateFmt)
    
    dtEndDate.Format = dtpCustom
    dtEndDate.CustomFormat = gDateFmt
    dtEndDate.Value = Format(Now, gDateFmt)
    
    dtAnyStartDate.Format = dtpCustom
    dtAnyStartDate.CustomFormat = gDateFmt
    dtAnyStartDate.Value = Format(Now, gDateFmt)
    
    dtAnyEndDate.Format = dtpCustom
    dtAnyEndDate.CustomFormat = gDateFmt
    dtAnyEndDate.Value = Format(Now, gDateFmt)
    
    Loading = False

End Sub
Private Sub cmbTour_Click()
Dim txtSQL$
  
    cmbGroup.clear
    If Len(cmbTour.List(cmbTour.listIndex)) > 0 Then
        txtSQL$ = "SELECT DISTINCT group_id, group_desc, convert(datetime, group_desc) FROM dbo.tour (nolock) WHERE tour_id = " & cmbTour.ItemData(cmbTour.listIndex) & " AND package_id > 0 ORDER BY convert(datetime, group_desc)"
        Call LoadBox(cmbGroup, txtSQL, 0)
    End If
End Sub

Private Sub cmbTour_KeyPress(KeyAscii As Integer)
Dim txtSQL$

    If KeyAscii = vbKeyReturn Then
        
        If Len(Trim(cmbTour.Text)) <= 0 Then Exit Sub
        
        If IsNumeric(cmbTour.Text) = True Then
            txtSQL = "SELECT DISTINCT tour_id, description FROM dbo.tour (nolock) WHERE tour_id = " & Val(cmbTour.Text) & " ORDER BY description"
        Else
            ' dc-mod #1541
            sKeyword = cmbTour.Text
            ' end
            If chkPastDates.Value = vbChecked Then
                txtSQL = "SELECT DISTINCT tour_id, description FROM dbo.tour (nolock) WHERE description like '" & Trim(FixQuote(cmbTour.Text)) & "%' ORDER BY description, tour_id"
            Else
                txtSQL = "SELECT DISTINCT tour_id, max(description) as description FROM dbo.tour (nolock) WHERE description like '" & Trim(FixQuote(cmbTour.Text)) & "%' GROUP BY tour_id HAVING MAX(tour_date) >= DateAdd(m, -6, getdate()) ORDER BY description, tour_id"
            End If
        End If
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
    
    If cmbTour.listIndex >= 0 Then Exit Sub
    
    If Len(Trim(cmbTour.Text)) <= 0 Then Exit Sub
    
    If IsNumeric(cmbTour.Text) = True Then
        txtSQL = "SELECT DISTINCT tour_id, description FROM dbo.tour (nolock) WHERE tour_id = " & Val(cmbTour.Text) & " ORDER BY description"
        Else
            ' dc-mod #1541
            sKeyword = cmbTour.Text
            ' end
        If chkPastDates.Value = vbChecked Then
            txtSQL = "SELECT DISTINCT tour_id, description FROM dbo.tour (nolock) WHERE description like '" & Trim(FixQuote(cmbTour.Text)) & "%' ORDER BY description, tour_id"
        Else
            txtSQL = "SELECT DISTINCT tour_id, max(description) as description FROM dbo.tour (nolock) WHERE description like '" & Trim(FixQuote(cmbTour.Text)) & "%' GROUP BY tour_id HAVING MAX(tour_date) >= DateAdd(m, -6, getdate()) ORDER BY description, tour_id"
        End If
    End If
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


Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub lstMode_Click()
    If lstMode.listIndex = 0 Then
        fme(0).Visible = True
        fme(1).Visible = False
        fme(2).Visible = False
        fme(3).Visible = False
        cmbTour.enabled = True
        cmbGroup.enabled = False
        dtStartDate.enabled = False
        dtEndDate.enabled = False
        cmbPackage.enabled = False
        grdPackage.enabled = False
        cmdPackage(0).enabled = False
        cmdPackage(1).enabled = False
        
        dtAnyStartDate.enabled = False
        dtAnyEndDate.enabled = False
        cmbAnyPackage.enabled = False
        grdAnyPackage.enabled = False
        cmdAnyPackage(0).enabled = False
        cmdAnyPackage(1).enabled = False
        
        txtRules(0).Visible = True
        txtRules(1).Visible = False
        txtPax.enabled = False
    ElseIf lstMode.listIndex = 1 Then
        fme(0).Visible = True
        fme(1).Visible = False
        fme(2).Visible = False
        fme(3).Visible = False
        cmbTour.enabled = True
        cmbGroup.enabled = True
        dtStartDate.enabled = False
        dtEndDate.enabled = False
        cmbPackage.enabled = False
        grdPackage.enabled = False
        cmdPackage(0).enabled = False
        cmdPackage(1).enabled = False
        
        dtAnyStartDate.enabled = False
        dtAnyEndDate.enabled = False
        cmbAnyPackage.enabled = False
        grdAnyPackage.enabled = False
        cmdAnyPackage(0).enabled = False
        cmdAnyPackage(1).enabled = False
        
        txtRules(0).Visible = True
        txtRules(1).Visible = False
        txtPax.enabled = False
    ElseIf lstMode.listIndex = 2 Then
        fme(0).Visible = False
        fme(1).Visible = True
        fme(2).Visible = False
        fme(3).Visible = False
        cmbTour.enabled = False
        cmbGroup.enabled = False
        dtStartDate.enabled = False
        dtEndDate.enabled = False
        cmbPackage.enabled = True
        grdPackage.enabled = True
        cmdPackage(0).enabled = True
        cmdPackage(1).enabled = True
        
        dtAnyStartDate.enabled = False
        dtAnyEndDate.enabled = False
        cmbAnyPackage.enabled = False
        grdAnyPackage.enabled = False
        cmdAnyPackage(0).enabled = False
        cmdAnyPackage(1).enabled = False
        
        txtRules(0).Visible = True
        txtRules(1).Visible = False
        txtPax.enabled = False
    ElseIf lstMode.listIndex = 3 Then
        fme(0).Visible = False
        fme(1).Visible = False
        fme(2).Visible = False
        fme(3).Visible = True
        cmbTour.enabled = False
        cmbGroup.enabled = False
        dtStartDate.enabled = False
        dtEndDate.enabled = False
        cmbPackage.enabled = False
        grdPackage.enabled = False
        cmdPackage(0).enabled = False
        cmdPackage(1).enabled = False
        
        dtAnyStartDate.enabled = True
        dtAnyEndDate.enabled = True
        cmbAnyPackage.enabled = True
        grdAnyPackage.enabled = True
        cmdAnyPackage(0).enabled = True
        cmdAnyPackage(1).enabled = True
        
        txtRules(0).Visible = False
        txtRules(1).Visible = True
        txtPax.enabled = True
    End If
End Sub

Private Sub txtFirstName_KeyPress(KeyAscii As Integer)
' allow upper and lower case A-Z, and backspace, and quote, and hyphen
If Not Chr$(KeyAscii) Like "[A-Za-z]" And KeyAscii <> 8 And KeyAscii <> 32 And KeyAscii <> 39 And KeyAscii <> 45 Then KeyAscii = 0
End Sub

Private Sub txtLastName_KeyPress(KeyAscii As Integer)
' allow upper and lower case A-Z, and backspace, and quote, and hyphen
If Not Chr$(KeyAscii) Like "[A-Za-z]" And KeyAscii <> 8 And KeyAscii <> 32 And KeyAscii <> 39 And KeyAscii <> 45 Then KeyAscii = 0
End Sub

Private Sub txtPax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Or KeyAscii = 9 Or KeyAscii = 32 Or KeyAscii = 43 Or (KeyAscii >= 48 And KeyAscii <= 57) Then
        KeyAscii = KeyAscii
    Else
        KeyAscii = 0
    End If
End Sub
