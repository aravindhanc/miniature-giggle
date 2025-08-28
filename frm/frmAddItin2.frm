VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAddItin2 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Itinerary"
   ClientHeight    =   4710
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   8475
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4710
   ScaleWidth      =   8475
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtDateRangeMax 
      Height          =   300
      Left            =   2880
      MaxLength       =   4
      TabIndex        =   14
      ToolTipText     =   "Enter Days to Build - Enter e.g. 1-10 which represents build days 1 to 10 inclusive."
      Top             =   1200
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   4200
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   3240
      Width           =   1095
   End
   Begin VB.CommandButton cmdRun 
      Caption         =   "Build Pax Itinerary"
      Height          =   375
      Left            =   2040
      TabIndex        =   5
      Top             =   3240
      Width           =   1695
   End
   Begin VB.ComboBox cboItineraryCity 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   2040
      TabIndex        =   4
      Tag             =   "city_id"
      ToolTipText     =   "Enter City to Build - Enter city name follow by tab."
      Top             =   2640
      Width           =   3255
   End
   Begin VB.TextBox txtItineraryId 
      Height          =   300
      Left            =   2040
      MaxLength       =   24
      TabIndex        =   3
      Text            =   "I-AAAAA-?_"
      ToolTipText     =   "Enter Itinerary Code -  Enter e.g. I-AAAAA-?_STD_2013 (max 25 characters)."
      Top             =   2160
      Width           =   3255
   End
   Begin VB.TextBox txtDateRange 
      Height          =   300
      Left            =   2040
      MaxLength       =   5
      TabIndex        =   0
      Text            =   "1-10"
      ToolTipText     =   "Enter Days to Build - Enter e.g. 1-10 which represents build days 1 to 10 inclusive."
      Top             =   1200
      Width           =   735
   End
   Begin MSComCtl2.DTPicker dtpickFrom 
      Height          =   300
      Index           =   0
      Left            =   2040
      TabIndex        =   1
      Tag             =   "begin_date"
      ToolTipText     =   "Enter From/To Date Range - Enter from date range."
      Top             =   1680
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   529
      _Version        =   393216
      CustomFormat    =   "dd MMM yyyy"
      Format          =   110493699
      CurrentDate     =   36984
   End
   Begin MSComCtl2.DTPicker dtpickFrom 
      Height          =   300
      Index           =   1
      Left            =   3840
      TabIndex        =   2
      Tag             =   "end_date"
      ToolTipText     =   "Enter From/To Date Range - Enter to date range."
      Top             =   1680
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   529
      _Version        =   393216
      CustomFormat    =   "dd MMM yyyy"
      Format          =   110493699
      CurrentDate     =   36984
   End
   Begin VB.Label lblCharCount 
      BackStyle       =   0  'Transparent
      Caption         =   "15 character(s) remaining."
      Height          =   255
      Left            =   5400
      TabIndex        =   13
      Top             =   2160
      Width           =   2415
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "City:"
      Height          =   300
      Index           =   4
      Left            =   240
      TabIndex        =   11
      Top             =   2640
      Width           =   1695
   End
   Begin VB.Label txtItinerary 
      BackStyle       =   0  'Transparent
      Caption         =   "AAAAA"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   480
      TabIndex        =   10
      Top             =   600
      Width           =   7575
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Itinerary Code:"
      Height          =   300
      Index           =   0
      Left            =   240
      TabIndex        =   9
      Top             =   2160
      Width           =   1695
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackStyle       =   0  'Transparent
      Caption         =   "to"
      ForeColor       =   &H80000008&
      Height          =   300
      Index           =   3
      Left            =   3480
      TabIndex        =   8
      Tag             =   "1"
      Top             =   1680
      Width           =   255
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackStyle       =   0  'Transparent
      Caption         =   "Date From:"
      ForeColor       =   &H80000008&
      Height          =   300
      Index           =   2
      Left            =   240
      TabIndex        =   7
      Tag             =   "1"
      Top             =   1680
      Width           =   1695
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Days to Build:"
      Height          =   300
      Index           =   1
      Left            =   240
      TabIndex        =   6
      Top             =   1200
      Width           =   1695
   End
End
Attribute VB_Name = "frmAddItin2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' ****************************************************************
' dc-mod #1616  2013-07-05  Change itinerary id to uppercase
' ****************************************************************

Private Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long) As Long
Private Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long

Private Const ES_UPPERCASE = &H8&
Private Const GWL_STYLE = (-16)

Private Sub cboItineraryCity_KeyPress(KeyAscii As Integer)
Dim txtSQL$

    If KeyAscii = 13 Then
        If cboItineraryCity.ListIndex >= 0 Then Exit Sub
        If Len(Trim$(cboItineraryCity.Text)) <= 0 Then Exit Sub
        txtSQL$ = "SELECT city_id, city_name FROM dbo.city_view WHERE city_name like '" & Trim(FixQuote(cboItineraryCity.Text)) & "%' ORDER BY city_name"
        Call LoadBox(cboItineraryCity, txtSQL$, 0)
    End If

End Sub

Private Sub cboItineraryCity_LostFocus()
Dim txtSQL$

    If cboItineraryCity.ListIndex >= 0 Then Exit Sub
    If Len(Trim$(cboItineraryCity.Text)) <= 0 Then Exit Sub
    txtSQL$ = "SELECT city_id, city_name FROM dbo.city_view WHERE city_name like '" & Trim(FixQuote(cboItineraryCity.Text)) & "%' ORDER BY city_name"
    Call LoadBox(cboItineraryCity, txtSQL$, 0)
End Sub

Private Sub txtDateRange_KeyPress(KeyAscii As Integer)
    If KeyAscii = 32 Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtItineraryId_KeyPress(KeyAscii As Integer)
    If KeyAscii = 32 Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtItineraryId_KeyUp(KeyCode As Integer, Shift As Integer)
    lblCharCount.Caption = (25 - (Len(txtItineraryId.Text) + 1)) & " character(s) remaining."
End Sub

Private Sub cmdCancel_Click()
    Me.Hide
End Sub

Private Sub cmdRun_Click()
Dim txtSQL$
Dim txtSQL2$
Dim itineraryId
Dim itineraryNId
Dim itineraryCity
Dim dateRange
Dim dateFrom
Dim dateTo
Dim dateTime
Dim errMessage

    If Len(Trim$(txtItineraryId.Text)) <= 0 Then
        errMessage = errMessage & "- Enter an itinerary code." & vbCrLf
    End If
    If Right(txtItineraryId.Text, 1) = "_" Then
        errMessage = errMessage & "- Enter a valid itinerary code (I-AAAA-?_STD_YYYY)." & vbCrLf
    End If
    If InStr(txtItineraryId.Text, "?") <= 0 Then
        errMessage = errMessage & "- Enter a valid itinerary code (I-AAAA-?_STD_YYYY)." & vbCrLf
    End If
    If Len(Trim$(txtDateRange.Text)) <= 0 Then
        errMessage = errMessage & "- Enter a daterange before run." & vbCrLf
    End If
    If UBound(Split(txtDateRange.Text, "-")) <> 1 Then
        errMessage = errMessage & "- Enter a valid numeric daterange (1-10)." & vbCrLf
    End If
    If Not IsNumeric(Split(txtDateRange.Text, "-")(0)) Or Not IsNumeric(Split(txtDateRange.Text, "-")(1)) Then
        errMessage = errMessage & "- Enter a valid numeric daterange (1-10)." & vbCrLf
    End If
    If CInt(Split(txtDateRange.Text, "-")(1)) > CInt(txtDateRangeMax.Text) Then
        errMessage = errMessage & "- Enter a valid numeric daterange (e.g. maximum days to build is " & CInt(txtDateRangeMax.Text) & " )." & vbCrLf
    End If
    If dtpickFrom(0).Value > dtpickFrom(1).Value Then
        errMessage = errMessage & "- Please check the date range" & vbCrLf
    End If
    If cboItineraryCity.ListIndex < 0 Then
        errMessage = errMessage & "- Select a city." & vbCrLf
    End If
    If Len(errMessage) > 0 Then
        errMessage = "Please check the following error:" & vbCrLf & vbCrLf & errMessage
        Call MsgBox(errMessage, vbExclamation, GetAppTitle)
        Exit Sub
    End If

    itineraryId = txtItineraryId.Text
    itineraryCity = cboItineraryCity.ItemData(cboItineraryCity.ListIndex)
    dateRange = Split(txtDateRange.Text, "-")
    dateFrom = dtpickFrom(0).Value
    dateTo = dtpickFrom(1).Value
    itineraryTime = "23:00:00"
    
    ' Check Itinerary Exist!
    txtSQL$ = "SELECT itinerary_id FROM itinerary_header WHERE itinerary_id in ("
    For h = dateRange(0) To dateRange(1)
        If Len(txtSQL2$) > 0 Then
            txtSQL2$ = txtSQL2$ & ","
        End If
        txtSQL2$ = txtSQL2$ & "'" & Replace(itineraryId, "?", Lpad(h & "", "0", 2)) & "'"
    Next
    txtSQL$ = txtSQL$ & txtSQL2$ & ")"
    'MsgBox txtSQL$
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        Call MsgBox("Itinerary code '" & itineraryId & "' already exists.", vbExclamation, GetAppTitle)
        Exit Sub
    End If
    ' Build Bulk Insert Statement
    txtSQL$ = "INSERT INTO itinerary_header (itinerary_id, trip_id, city_id, max_mileage, total_time, web_page, [description], remarks, id, [status])" & vbCrLf
    txtSQL2$ = "INSERT INTO package_detail (package_id, detail_day, itinerary_id, [start_date], end_date, days_of_week, link_group, itinerary_time)" & vbCrLf
    For i = dateRange(0) To dateRange(1)
        itineraryNId = Replace(itineraryId, "?", Lpad(i & "", "0", 2))
        If i = CInt(dateRange(1)) Then
            itineraryTime = "01:00:00"
        ElseIf i > 1 Then
            itineraryTime = "10:00:00"
        End If
        If (InStr(txtSQL$, "SELECT") > 0) Then
            txtSQL$ = txtSQL$ & "UNION ALL" & vbCrLf
        End If
        txtSQL$ = txtSQL$ & "SELECT '" & itineraryNId & "', 0, " & itineraryCity & ", 0, 0, '', 'TBC', '', 0, 1" & vbCrLf
        If (InStr(txtSQL2$, "SELECT") > 0) Then
            txtSQL2$ = txtSQL2$ & "UNION ALL" & vbCrLf
        End If
        txtSQL2$ = txtSQL2$ & "SELECT '" & Me.Tag & "'," & i & ", '" & itineraryNId & "', CONVERT(DATETIME,'" & Format(dateFrom, "dd/MM/yyyy") & "'), CONVERT(DATETIME,'" & Format(dateTo, "dd/MM/yyyy") & "'), 'SMTWRFJ', 0, '" & itineraryTime & "'" & vbCrLf
    Next
    ' Create Itinerary Headers
    txtSQL$ = txtSQL$ & "GO"
    gDB.BeginTrans
    If ATTEMPT(0, TRANSACTION, txtSQL$, True) < 0 Then
        gDB.RollbackTrans
        Exit Sub
    End If
    ' Create Package Details
    txtSQL2$ = txtSQL2$ & "GO"
    If ATTEMPT(0, TRANSACTION, txtSQL2$, True) < 0 Then
        gDB.RollbackTrans
        Exit Sub
    End If
    gDB.CommitTrans
    
    Me.Hide
End Sub

Private Sub Form_Activate()
    Call txtItineraryId_KeyUp(0, 0)
    If cboItineraryCity.ListIndex >= 0 Then
        cboItineraryCity.clear
    End If
End Sub

Private Sub Form_Load()
Dim lStyle As Long
    
    lStyle = GetWindowLong(txtItineraryId.hwnd, GWL_STYLE)
    SetWindowLong txtItineraryId.hwnd, GWL_STYLE, lStyle Or ES_UPPERCASE
End Sub
