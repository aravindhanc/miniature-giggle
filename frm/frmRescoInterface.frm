VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmRescoInterface 
   Caption         =   "RESCO Interface"
   ClientHeight    =   10095
   ClientLeft      =   465
   ClientTop       =   450
   ClientWidth     =   14190
   LinkTopic       =   "Form1"
   ScaleHeight     =   10095
   ScaleWidth      =   14190
   Begin VB.Frame Frame5 
      Caption         =   "Load Pre/Post Hotel Codes"
      Height          =   975
      Left            =   120
      TabIndex        =   29
      Top             =   0
      Width           =   9855
      Begin VB.OptionButton optMode 
         Caption         =   "Load Cruise && Hotel Category List"
         Height          =   375
         Index           =   6
         Left            =   7080
         TabIndex        =   6
         Top             =   480
         Width           =   2655
      End
      Begin VB.OptionButton optMode 
         Caption         =   "Load Pre/Post Hotel Codes"
         Height          =   255
         Index           =   5
         Left            =   4560
         TabIndex        =   5
         Top             =   600
         Width           =   2415
      End
      Begin VB.OptionButton optMode 
         Caption         =   "Load Miscellaneous Codes"
         Height          =   255
         Index           =   4
         Left            =   2160
         TabIndex        =   4
         Top             =   600
         Width           =   2295
      End
      Begin VB.OptionButton optMode 
         Caption         =   "Load Transfer Codes"
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   3
         Top             =   600
         Width           =   1935
      End
      Begin VB.OptionButton optMode 
         Caption         =   "Load Tour Hotel Codes"
         Height          =   255
         Index           =   2
         Left            =   4560
         TabIndex        =   2
         Top             =   240
         Width           =   2175
      End
      Begin VB.OptionButton optMode 
         Caption         =   "Load Cruise Codes"
         Height          =   255
         Index           =   1
         Left            =   2160
         TabIndex        =   1
         Top             =   240
         Width           =   1695
      End
      Begin VB.OptionButton optMode 
         Caption         =   "Process Bookings"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   0
         Top             =   240
         Value           =   -1  'True
         Width           =   1575
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Environment"
      Height          =   2895
      Left            =   10080
      TabIndex        =   27
      Top             =   0
      Width           =   4095
      Begin VB.Frame Frame2 
         Height          =   1215
         Left            =   120
         TabIndex        =   39
         Top             =   840
         Width           =   3855
         Begin VB.OptionButton optCompany 
            Caption         =   "Mekong Company"
            Height          =   255
            Index           =   2
            Left            =   120
            TabIndex        =   38
            Top             =   840
            Width           =   1815
         End
         Begin VB.OptionButton optCompany 
            Caption         =   "USD Company"
            Height          =   255
            Index           =   1
            Left            =   120
            TabIndex        =   37
            Top             =   530
            Width           =   1455
         End
         Begin VB.OptionButton optCompany 
            Caption         =   "Swiss Company"
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   36
            Top             =   240
            Value           =   -1  'True
            Width           =   1455
         End
      End
      Begin VB.Frame Frame1 
         Height          =   615
         Left            =   120
         TabIndex        =   32
         Top             =   240
         Width           =   3855
         Begin VB.OptionButton optDB 
            Caption         =   "Development"
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   33
            Tag             =   "DEV"
            Top             =   240
            Width           =   1335
         End
         Begin VB.OptionButton optDB 
            Caption         =   "Test"
            Height          =   255
            Index           =   1
            Left            =   1800
            TabIndex        =   34
            Tag             =   "TEST"
            Top             =   240
            Width           =   735
         End
         Begin VB.OptionButton optDB 
            Caption         =   "Live"
            Height          =   255
            Index           =   2
            Left            =   2880
            TabIndex        =   35
            Tag             =   "LIVE"
            Top             =   240
            Value           =   -1  'True
            Width           =   855
         End
      End
      Begin VB.TextBox txtUserId 
         Height          =   285
         Left            =   1200
         MaxLength       =   50
         TabIndex        =   40
         Top             =   2160
         Width           =   2775
      End
      Begin VB.TextBox txtPassword 
         Height          =   285
         Left            =   1200
         MaxLength       =   50
         TabIndex        =   41
         Top             =   2520
         Width           =   2775
      End
      Begin VB.Label Label3 
         Caption         =   "UserId :"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   31
         Top             =   2175
         Width           =   615
      End
      Begin VB.Label Label3 
         Caption         =   "Password :"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   30
         Top             =   2535
         Width           =   855
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "Exit"
      Height          =   375
      Left            =   12360
      TabIndex        =   21
      Top             =   9600
      Width           =   1575
   End
   Begin VB.CommandButton cmdProcess 
      Caption         =   "Process"
      Height          =   375
      Left            =   9600
      TabIndex        =   20
      Top             =   9600
      Width           =   1575
   End
   Begin VB.CheckBox chkSelectAll 
      Caption         =   "Select All"
      Height          =   255
      Left            =   1560
      TabIndex        =   19
      Top             =   9720
      Width           =   1095
   End
   Begin VB.CheckBox chkClearAll 
      Caption         =   "Clear All"
      Height          =   255
      Left            =   240
      TabIndex        =   18
      Top             =   9720
      Width           =   1095
   End
   Begin VB.Frame fmeReservations 
      Caption         =   "Reservations"
      Height          =   6375
      Left            =   120
      TabIndex        =   22
      Top             =   3120
      Width           =   13935
      Begin MSFlexGridLib.MSFlexGrid grdRes 
         Height          =   6015
         Left            =   120
         TabIndex        =   17
         Top             =   240
         Width           =   13695
         _ExtentX        =   24156
         _ExtentY        =   10610
         _Version        =   393216
         WordWrap        =   -1  'True
         AllowUserResizing=   1
      End
   End
   Begin VB.Frame fmeSearch 
      Caption         =   "Tour Series / Res# Selection :"
      Height          =   1335
      Left            =   120
      TabIndex        =   23
      Top             =   1080
      Width           =   9855
      Begin VB.TextBox txtTripId 
         Height          =   285
         Left            =   8160
         MaxLength       =   8
         TabIndex        =   9
         Top             =   240
         Width           =   1335
      End
      Begin VB.Frame fra 
         Caption         =   "Reservation Status"
         Height          =   615
         Index           =   0
         Left            =   120
         TabIndex        =   26
         Top             =   600
         Width           =   8055
         Begin VB.CheckBox chkStat 
            Caption         =   "On Request"
            Height          =   255
            Index           =   0
            Left            =   6600
            TabIndex        =   15
            Tag             =   "R"
            Top             =   240
            Visible         =   0   'False
            Width           =   1215
         End
         Begin VB.CheckBox chkStat 
            Caption         =   "Cancelled"
            Height          =   255
            Index           =   3
            Left            =   3720
            TabIndex        =   13
            Tag             =   "X"
            Top             =   240
            Value           =   1  'Checked
            Width           =   1095
         End
         Begin VB.CheckBox chkStat 
            Caption         =   "Operation"
            Height          =   255
            Index           =   2
            Left            =   120
            TabIndex        =   10
            Tag             =   "O"
            Top             =   240
            Value           =   1  'Checked
            Width           =   1095
         End
         Begin VB.CheckBox chkStat 
            Caption         =   "Confirmed"
            Height          =   255
            Index           =   1
            Left            =   1440
            TabIndex        =   11
            Tag             =   "Q"
            Top             =   240
            Width           =   1095
         End
         Begin VB.CheckBox chkStat 
            Caption         =   "Cancelled Option"
            Height          =   255
            Index           =   5
            Left            =   4920
            TabIndex        =   14
            Tag             =   "XU"
            Top             =   240
            Width           =   1575
         End
         Begin VB.CheckBox chkStat 
            Caption         =   "Option"
            Height          =   255
            Index           =   4
            Left            =   2760
            TabIndex        =   12
            Tag             =   "U"
            Top             =   240
            Width           =   855
         End
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "Search"
         Height          =   375
         Left            =   8280
         TabIndex        =   16
         Top             =   720
         Width           =   1215
      End
      Begin VB.ComboBox cmbGroup 
         Height          =   315
         Left            =   5160
         Style           =   2  'Dropdown List
         TabIndex        =   8
         Top             =   240
         Width           =   2295
      End
      Begin VB.ComboBox cmbTour 
         Height          =   315
         Left            =   720
         TabIndex        =   7
         Top             =   240
         Width           =   3255
      End
      Begin VB.Label Label2 
         Caption         =   "Res# :"
         Height          =   255
         Index           =   1
         Left            =   7560
         TabIndex        =   28
         Top             =   255
         Width           =   615
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Dept. Date :"
         Height          =   255
         Index           =   0
         Left            =   4080
         TabIndex        =   25
         Top             =   255
         Width           =   975
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Tour :"
         Height          =   255
         Left            =   120
         TabIndex        =   24
         Top             =   255
         Width           =   495
      End
   End
   Begin VB.Label lblCompany 
      Alignment       =   2  'Center
      Caption         =   "NB : SWISS Company"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   495
      Left            =   2520
      TabIndex        =   42
      Top             =   2520
      Width           =   6015
   End
End
Attribute VB_Name = "frmRescoInterface"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Type STARTUPINFO
      cb As Long
      lpReserved As String
      lpDesktop As String
      lpTitle As String
      dwX As Long
      dwY As Long
      dwXSize As Long
      dwYSize As Long
      dwXCountChars As Long
      dwYCountChars As Long
      dwFillAttribute As Long
      dwFlags As Long
      wShowWindow As Integer
      cbReserved2 As Integer
      lpReserved2 As Long
      hStdInput As Long
      hStdOutput As Long
      hStdError As Long
   End Type

   Private Type PROCESS_INFORMATION
      hProcess As Long
      hThread As Long
      dwProcessID As Long
      dwThreadID As Long
   End Type

   Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal _
      hHandle As Long, ByVal dwMilliseconds As Long) As Long

   Private Declare Function CreateProcessA Lib "kernel32" (ByVal _
      lpApplicationName As String, ByVal lpCommandLine As String, ByVal _
      lpProcessAttributes As Long, ByVal lpThreadAttributes As Long, _
      ByVal bInheritHandles As Long, ByVal dwCreationFlags As Long, _
      ByVal lpEnvironment As Long, ByVal lpCurrentDirectory As String, _
      lpStartupInfo As STARTUPINFO, lpProcessInformation As _
      PROCESS_INFORMATION) As Long

   Private Declare Function CloseHandle Lib "kernel32" _
      (ByVal hObject As Long) As Long

   Private Declare Function GetExitCodeProcess Lib "kernel32" _
      (ByVal hProcess As Long, lpExitCode As Long) As Long

   Private Const NORMAL_PRIORITY_CLASS = &H20&
   Private Const INFINITE = -1&
   
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

   Public Function ExecCmd(cmdLine$)
      Dim proc As PROCESS_INFORMATION
      Dim start As STARTUPINFO

      ' Initialize the STARTUPINFO structure:
      start.cb = Len(start)

      ' Start the shelled application:
      Ret& = CreateProcessA(vbNullString, cmdLine$, 0&, 0&, 1&, _
         NORMAL_PRIORITY_CLASS, 0&, vbNullString, start, proc)

      ' Wait for the shelled application to finish:
         Ret& = WaitForSingleObject(proc.hProcess, INFINITE)
         Call GetExitCodeProcess(proc.hProcess, Ret&)
         Call CloseHandle(proc.hThread)
         Call CloseHandle(proc.hProcess)
         ExecCmd = Ret&
   End Function

Private Sub chkClearAll_Click()
Dim i As Integer

    'Clear all selections
    If chkClearAll.Value = vbChecked Then
        For i = 1 To grdRes.Rows - 1
            If grdRes.TextMatrix(i, 1) = "x" Then
                grdRes.TextMatrix(i, 1) = ""
            End If
        Next i
        chkSelectAll.Value = vbUnchecked
    End If
End Sub


Private Sub chkSelectAll_Click()
Dim i As Integer

    'Select all selections
    If chkSelectAll.Value = vbChecked Then
        For i = 1 To grdRes.Rows - 1
            If grdRes.TextMatrix(i, 1) = "" Then
                grdRes.TextMatrix(i, 1) = "x"
            End If
        Next i
        chkClearAll.Value = vbUnchecked
    End If
    
End Sub

Private Sub cmbTour_Click()
Dim txtSQL As String

    'Load tour box
    cmbGroup.clear
    If Len(cmbTour.List(cmbTour.ListIndex)) > 0 Then
        txtSQL = "SELECT DISTINCT group_id, group_desc FROM dbo.tour (nolock) WHERE tour_id = " & cmbTour.ItemData(cmbTour.ListIndex) & " AND package_id > 0 "
        Call LoadBox(cmbGroup, txtSQL, 0)
    End If

End Sub

Private Sub cmbTour_KeyPress(KeyAscii As Integer)
Dim txtSQL As String

    'Load tour box
    If KeyAscii = vbKeyReturn Then
        If Len(Trim(cmbTour.Text)) <= 0 Then Exit Sub
        If IsNumeric(cmbTour.Text) = True Then
            txtSQL = "SELECT DISTINCT tour_id, description FROM dbo.tour (nolock) WHERE tour_id = " & Val(cmbTour.Text) & " ORDER BY description"
        Else
            txtSQL = "SELECT DISTINCT tour_id, description FROM dbo.tour (nolock) WHERE description like '" & Trim(FixQuote(cmbTour.Text)) & "%' ORDER BY description"
        End If
        If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
            Do Until RECSET(0).EOF
                cmbTour.AddItem RECSET(0)("tour_id") & " - " & RECSET(0)("description")
                cmbTour.ItemData(cmbTour.NewIndex) = RECSET(0)("tour_id")
            RECSET(0).MoveNext
            Loop
        End If
        cmbTour.ListIndex = cmbTour.NewIndex
    End If

End Sub

Private Sub cmbTour_LostFocus()
Dim txtSQL As String

    'Load tour box
    If cmbTour.ListIndex >= 0 Then Exit Sub
    If Len(Trim(cmbTour.Text)) <= 0 Then Exit Sub
    If IsNumeric(cmbTour.Text) = True Then
        txtSQL = "SELECT DISTINCT tour_id, description FROM dbo.tour (nolock) WHERE tour_id = " & Val(cmbTour.Text) & " ORDER BY description"
    Else
        txtSQL = "SELECT DISTINCT tour_id, description FROM dbo.tour (nolock) WHERE description like '" & Trim(FixQuote(cmbTour.Text)) & "%' ORDER BY description"
    End If
    cmbTour.clear
    If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
        Do Until RECSET(0).EOF
            cmbTour.AddItem RECSET(0)("tour_id") & " - " & RECSET(0)("description")
            cmbTour.ItemData(cmbTour.NewIndex) = RECSET(0)("tour_id")
        RECSET(0).MoveNext
        Loop
        cmbTour.ListIndex = cmbTour.NewIndex
    End If

End Sub

Private Sub cmdExit_Click()
    Unload Me
End Sub

Private Sub cmdProcess_Click()
Dim i As Integer
Dim res_selected As Boolean
Dim RetVal As Long
Dim smp As VB6MousePointer
Dim env As String
Dim Company As String
Dim mode As Integer
Dim msg As String

    On Error GoTo 0
    
    If Trim(txtUserId.Text) = "" Or Trim(txtPassword.Text) = "" Then
        Call MsgBox("Enter Login Details.", vbExclamation, GetAppTitle)
        Exit Sub
    End If

    mode = 0
    If optMode(0).Value = True Then
        'Process Bookings
        mode = 0
    ElseIf optMode(1).Value = True Then
        'Load Cruise Codes
        mode = 1
    ElseIf optMode(2).Value = True Then
        'Load Tour Hotel Codes
        mode = 2
    ElseIf optMode(3).Value = True Then
        'Load Transfer Codes
        mode = 3
    ElseIf optMode(4).Value = True Then
        'Load Miscellaneous Codes
        mode = 4
    ElseIf optMode(5).Value = True Then
        'Load Pre/Post Hotel codes
        mode = 5
    ElseIf optMode(6).Value = True Then
        'Load Cruise & Hotel Category Master List
        mode = 6
    End If

    env = "UNKNOWN"
    If optDB(0).Value = True Then
        env = "DEV"
    ElseIf optDB(1).Value = True Then
        env = "TEST"
    ElseIf optDB(2).Value = True Then
        env = "LIVE"
    End If
    
    Company = "USD"
    If optCompany(0).Value = True Then
        Company = "SWISS"
    ElseIf optCompany(1).Value = True Then
        Company = "USD"
    ElseIf optCompany(2).Value = True Then
        Company = "MEKONG"
    End If
    
    'Process Bookings
    If optMode(0).Value = True Then
    
        res_selected = False
        For i = 1 To grdRes.Rows - 1
            If grdRes.TextMatrix(i, 1) = "x" And grdRes.TextMatrix(i, 2) <> "" Then
                res_selected = True
                Exit For
            End If
        Next i
    
        If res_selected = False Then
            Call MsgBox("Select a reservation(s).", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        msg = "SWISS Company"
        If optCompany(0).Value = True Then
            msg = "SWISS Company"
        ElseIf optCompany(1).Value = True Then
            msg = "USD Company"
        ElseIf optCompany(2).Value = True Then
            msg = "MEKONG Company"
        End If
        
        If MsgBox("Are you sure you wish to process these reservations into the RESCO system under the " & msg & " login?", vbYesNo, "Confirm - " & msg) = vbNo Then Exit Sub
    
        'Process each reservation
        For i = 1 To grdRes.Rows - 1
            If grdRes.TextMatrix(i, 1) = "x" Then
                If Trim(grdRes.TextMatrix(i, 9)) <> "" And (Trim(grdRes.TextMatrix(i, 5)) <> "X") Then
                    grdRes.TextMatrix(i, 10) = "Success - Already Booked"
                Else
                    SetMousePointer vb6Hourglass
                    
                    RetVal = 0
                    RetVal = ExecCmd(gRescoApplicationPath & "RescoB2BApplication.exe " & mode & " " & env & " " & Trim(txtUserId.Text) & " " & Trim(txtPassword.Text) & " " & FixQuote(gUSRID) & " " & grdRes.TextMatrix(i, 2) & " " & Company)
                    If RetVal = 0 Then
                        grdRes.TextMatrix(i, 10) = "Success"
                    Else
                        grdRes.TextMatrix(i, 10) = "Failed"
                    End If
                    
                    SetMousePointer vb6Arrow
                    
                    txtSQL$ = "SELECT isnull(th.amadeus_booking_id, '') as amadeus_booking_id FROM dbo.trip_header (nolock) as th WHERE th.trip_id = " & grdRes.TextMatrix(i, 2)
                    If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
                        grdRes.TextMatrix(i, 9) = RECSET(0)("amadeus_booking_id")
                    End If
                    If RetVal <> 0 Then
                        If MsgBox("The reservation (" & CStr(grdRes.TextMatrix(i, 2)) & ") has failed to book into the RESCO system, would you like to continue to process the other reservations into the RESCO system?", vbYesNo, "Confirm") = vbNo Then
                            Exit Sub
                        End If
                    End If
                End If
            End If
        Next i
    
        Call MsgBox("RESCO Interface Process Completed.", vbExclamation, GetAppTitle)
        
    Else
        
        'Load Cruise & Hotel Category Master List
        If optMode(6).Value = True Then
            Call MsgBox("**NOTE**....This option takes MANY hours to run. It has been designed so that you can continually run this option until it returns a status of 'SUCCESS'", vbOKOnly, "Confirm")
        End If
        
        If MsgBox("Are you sure you wish to load these codes into the Odyssey system?", vbYesNo, "Confirm") = vbNo Then Exit Sub
    
        SetMousePointer vb6Hourglass
        
        RetVal = 0
        RetVal = ExecCmd(gRescoApplicationPath & "RescoB2BApplication.exe " & mode & " " & env & " " & Trim(txtUserId.Text) & " " & Trim(txtPassword.Text) & " " & FixQuote(gUSRID) & " 0 " & Company)
        
        SetMousePointer vb6Arrow
        
        If RetVal = 0 Then
            Call MsgBox("RESCO Process Completed Successfully.", vbExclamation, GetAppTitle)
        Else
            Call MsgBox("RESCO Process Failed. Please try again.", vbExclamation, GetAppTitle)
        End If
    End If

    SetMousePointer smp

End Sub

Private Sub cmdSearch_Click()
Dim i As Integer
Dim checked As Boolean
Dim txtSQL As String
Dim Status As String

    If cmbTour.ListIndex < 0 And cmbGroup.ListIndex < 0 And Trim(txtTripId.Text) = "" Then
        Call MsgBox("Select a tour and departure date OR enter a Reservation#.", vbExclamation, GetAppTitle)
        Exit Sub
    End If

    If Trim(txtTripId.Text) <> "" Then
    
        'Search by Reservation#
        
        If Val(txtTripId) <= 0 Then
            Call MsgBox("Enter a valid Reservation#.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
    
        txtSQL = "SELECT th.trip_id " & _
                            ", '' " & _
                            ", th.trip_id " & _
                            ", dbo.udf_gettourcodes(th.trip_id) as packages " & _
                            ", convert(varchar(11), th.start_date, 106) as start_date " & _
                            ", th.status1 " & _
                            ", dbo.udf_TripStatusDesc(th.status1) as status " & _
                            ", pv.pax_count " & _
                            ", th.group_name " & _
                            ", isnull(th.amadeus_booking_id, '') as ama_booking_id " & _
                            ", '' as interface_status " & _
                "FROM dbo.trip_header(nolock)  as th " & _
                "INNER JOIN dbo.pax_count_view (nolock) as pv ON th.trip_id = pv.trip_id " & _
                "WHERE th.trip_id = " & Val(txtTripId.Text)
    Else
    
        'Search by Tour Series
        
        If cmbTour.ListIndex < 0 Or cmbGroup.ListIndex < 0 Then
            Call MsgBox("Select a tour and departure date.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        'Validate reservation status
        checked = False
        For i = 0 To 5
            If chkStat(i).Value = vbChecked Then
                checked = True
                Exit For
            End If
        Next i
        If checked = False Then
            Call MsgBox("Select a reservation status.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        
        'Store reservation status
        Status = ""
        For i = 0 To 5
            If chkStat(i).Value = vbChecked Then
                If Status = "" Then
                    Status = "'" & chkStat(i).Tag & "'"
                Else
                    Status = Status & ", '" & chkStat(i).Tag & "'"
                End If
            End If
        Next i
    
        txtSQL = "SELECT DISTINCT tmp01.trip_id " & _
                            ", '' " & _
                            ", tmp01.trip_id " & _
                            ", dbo.udf_gettourcodes(tmp01.trip_id) as packages " & _
                            ", convert(varchar(11), th.start_date, 106) as start_date " & _
                            ", th.status1 " & _
                            ", dbo.udf_TripStatusDesc(th.status1) as status " & _
                            ", pv.pax_count " & _
                            ", th.group_name " & _
                            ", isnull(th.amadeus_booking_id, '') as ama_booking_id " & _
                            ", '' as interface_status " & _
                " FROM ( " & _
                        " SELECT DISTINCT trip_id " & _
                        " FROM dbo.tour(nolock) " & _
                        " INNER JOIN dbo.fit_trip_detail_supplier (nolock) as ftds ON tour.package_id = ftds.package_id " & _
                                                        " AND tour.tour_date = CONVERT(datetime, CONVERT(varchar(16), ftds.detail_date, 106)) " & _
                                                        " AND supplier_type = 0 " & _
                        " WHERE tour.tour_id = " & cmbTour.ItemData(cmbTour.ListIndex) & _
                        " AND tour.group_id = " & cmbGroup.ItemData(cmbGroup.ListIndex) & _
                    " ) as tmp01 " & _
                " INNER JOIN dbo.trip_header (nolock) as th ON tmp01.trip_id = th.trip_id " & _
                " INNER JOIN dbo.pax_count_view (nolock) as pv ON tmp01.trip_id = pv.trip_id " & _
                " AND th.status1 IN (" & Status & ") " & _
                " ORDER BY start_date, tmp01.trip_id"
    
    End If
    Call LoadGrid(grdRes, txtSQL, "x" & vbTab & "Res #" & vbTab & "Packages" & vbTab & "Dept Date" & vbTab & "Status1" & vbTab & "Status" & vbTab & "Pax" & vbTab & "Lead Pax" & vbTab & "AMA Res#" & vbTab & "Interface Status")
    
End Sub

Private Sub Form_Load()
    cmbTour.clear
    cmbGroup.clear
    
    With grdRes
        .Cols = 11
        .ColWidth(0) = 0                        'Trip Id
        .ColWidth(1) = 200                      'x
        .ColWidth(2) = 1000                     'Trip Id
        .ColAlignment(2) = flexAlignLeftBottom
        .ColWidth(3) = 2500                     'Packages
        .ColAlignment(3) = flexAlignLeftBottom
        .ColWidth(4) = 1200                     'Dept Date
        .ColAlignment(4) = flexAlignLeftBottom
        .ColWidth(5) = 0                        'status1
        .ColAlignment(5) = flexAlignLeftBottom
        .ColWidth(6) = 1000                     'status description
        .ColAlignment(6) = flexAlignLeftBottom
        .ColWidth(7) = 400                      'Pax#
        .ColAlignment(7) = flexAlignLeftBottom
        .ColWidth(8) = 3500                     'Lead Pax
        .ColAlignment(8) = flexAlignLeftBottom
        .ColWidth(9) = 1500                     'AMA Res#
        .ColAlignment(9) = flexAlignLeftBottom
        .ColWidth(10) = 2000                     'Interface Status
        .ColAlignment(10) = flexAlignLeftBottom
    End With
    
    ' Hide some options from the users
    If gSecureCode <> "ISYS" Then
        optMode(1).Visible = False
        optMode(2).Visible = False
        optMode(3).Visible = False
        optMode(4).Visible = False
        optMode(5).Visible = False
        optMode(6).Visible = False
        
        optDB(0).Visible = False
        optDB(1).Visible = False
    End If
    
    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub grdRes_Click()
    If grdRes.col = 1 Then
        If grdRes.TextMatrix(grdRes.row, 1) = "x" Then
           grdRes.TextMatrix(grdRes.row, 1) = ""
        Else
           grdRes.TextMatrix(grdRes.row, 1) = "x"
        End If
    End If
End Sub

Private Sub grdRes_DblClick()
    If grdRes.col = 10 Then
        LoadVBForm frmRescoLog
        frmRescoLog.Tag = grdRes.TextMatrix(grdRes.row, 2)
        frmRescoLog.Show vbModal
    End If
End Sub

Private Sub grdRes_KeyDown(KeyCode As Integer, Shift As Integer)
    If grdRes.col = 1 Then
        If KeyCode = vbKeyReturn Then
            If grdRes.TextMatrix(grdRes.row, 1) = "x" Then
                grdRes.TextMatrix(grdRes.row, 1) = ""
            Else
               grdRes.TextMatrix(grdRes.row, 1) = "x"
            End If
        End If
    End If
End Sub

Private Sub optCompany_Click(Index As Integer)
    If Index = 0 Then
        lblCompany.Caption = "NB : SWISS Company"
    ElseIf Index = 1 Then
        lblCompany.Caption = "NB : USD Company"
    ElseIf Index = 2 Then
        lblCompany.Caption = "NB : MEKONG Company"
    End If
End Sub

Private Sub optMode_Click(Index As Integer)
    Select Case Index
    Case 0
        fmeSearch.enabled = True
        fmeReservations.enabled = True
        chkClearAll.enabled = True
        chkSelectAll.enabled = True
    Case 1, 2, 3, 4, 5, 6
        fmeSearch.enabled = False
        fmeReservations.enabled = False
        chkClearAll.enabled = False
        chkSelectAll.enabled = False
    End Select

End Sub

Private Sub txtTripId_KeyPress(KeyAscii As Integer)
    ' Only allow digits and backspace
    If Not Chr$(KeyAscii) Like "[0-9]" And KeyAscii <> 8 Then KeyAscii = 0
End Sub
