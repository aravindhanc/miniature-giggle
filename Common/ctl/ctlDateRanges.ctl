VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Begin VB.UserControl ctlDateRanges 
   ClientHeight    =   5235
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   7800
   ScaleHeight     =   5235
   ScaleWidth      =   7800
   ToolboxBitmap   =   "ctlDateRanges.ctx":0000
   Begin VB.CheckBox chkLock 
      Height          =   255
      Index           =   0
      Left            =   7200
      TabIndex        =   21
      Top             =   2160
      Width           =   255
   End
   Begin VB.TextBox txtNumOf 
      Height          =   285
      Left            =   2400
      Locked          =   -1  'True
      TabIndex        =   4
      Top             =   1320
      Width           =   735
   End
   Begin VB.CheckBox chkBDate 
      Caption         =   "Use Booking Dates?"
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   480
      Width           =   2055
   End
   Begin VB.CheckBox chkDDate 
      Caption         =   "Use Departure Dates?"
      Height          =   255
      Left            =   120
      TabIndex        =   2
      Top             =   840
      Width           =   2055
   End
   Begin VB.TextBox txtPrdNum 
      Height          =   285
      Index           =   0
      Left            =   120
      Locked          =   -1  'True
      TabIndex        =   1
      Top             =   2160
      Width           =   495
   End
   Begin VB.ListBox lstDType 
      ForeColor       =   &H00800000&
      Height          =   1230
      Left            =   4200
      TabIndex        =   0
      Top             =   480
      Width           =   3375
   End
   Begin MSComCtl2.DTPicker SBDate 
      Height          =   315
      Index           =   0
      Left            =   960
      TabIndex        =   5
      Top             =   2160
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   556
      _Version        =   393216
      Format          =   58064897
      CurrentDate     =   37803
   End
   Begin MSComCtl2.DTPicker EBDate 
      Height          =   315
      Index           =   0
      Left            =   2400
      TabIndex        =   6
      Top             =   2160
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   556
      _Version        =   393216
      Format          =   58064897
      CurrentDate     =   37833
   End
   Begin MSComCtl2.DTPicker SDDate 
      Height          =   315
      Index           =   0
      Left            =   4080
      TabIndex        =   7
      Top             =   2160
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   556
      _Version        =   393216
      Format          =   58064897
      CurrentDate     =   37803
   End
   Begin MSComCtl2.DTPicker EDDate 
      Height          =   315
      Index           =   0
      Left            =   5520
      TabIndex        =   8
      Top             =   2160
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   556
      _Version        =   393216
      Format          =   58064897
      CurrentDate     =   37833
   End
   Begin MSComCtl2.DTPicker StartBDate 
      Height          =   315
      Left            =   2400
      TabIndex        =   9
      Top             =   480
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   556
      _Version        =   393216
      Format          =   58064897
      CurrentDate     =   37803
   End
   Begin MSComCtl2.DTPicker StartDDate 
      Height          =   315
      Left            =   2400
      TabIndex        =   10
      Top             =   840
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   556
      _Version        =   393216
      Format          =   58064897
      CurrentDate     =   37803
   End
   Begin VB.Label label3 
      Caption         =   "Lock?"
      Height          =   255
      Index           =   2
      Left            =   7080
      TabIndex        =   20
      Top             =   1920
      Width           =   495
   End
   Begin VB.Label lblDD 
      Caption         =   "to"
      Height          =   255
      Index           =   1
      Left            =   5520
      TabIndex        =   19
      Top             =   1920
      Width           =   375
   End
   Begin VB.Label lblBD 
      Caption         =   "to"
      Height          =   255
      Index           =   1
      Left            =   2400
      TabIndex        =   18
      Top             =   1920
      Width           =   375
   End
   Begin VB.Label lblDD 
      Caption         =   "Departures from"
      Height          =   255
      Index           =   0
      Left            =   4080
      TabIndex        =   17
      Top             =   1920
      Width           =   1215
   End
   Begin VB.Label label3 
      Caption         =   "Number of Date Ranges"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   16
      Top             =   1320
      Width           =   1935
   End
   Begin MSForms.SpinButton spinRange 
      Height          =   255
      Left            =   3480
      TabIndex        =   15
      Top             =   1320
      Width           =   495
      Size            =   "873;450"
      Min             =   1
      Max             =   24
      Position        =   1
   End
   Begin VB.Label lblBD 
      Caption         =   "Bookings from"
      Height          =   255
      Index           =   0
      Left            =   960
      TabIndex        =   14
      Top             =   1920
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "Period#"
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   13
      Top             =   1920
      Width           =   735
   End
   Begin VB.Label label3 
      Caption         =   "Calculate dates as:"
      Height          =   255
      Index           =   1
      Left            =   4200
      TabIndex        =   12
      Top             =   120
      Width           =   2055
   End
   Begin VB.Label lblBeginBD 
      Caption         =   "Starting date"
      Height          =   255
      Left            =   2400
      TabIndex        =   11
      Top             =   120
      Width           =   1095
   End
   Begin VB.Line Line1 
      X1              =   120
      X2              =   7560
      Y1              =   1800
      Y2              =   1800
   End
End
Attribute VB_Name = "ctlDateRanges"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Property Let UseDepartureDates(useEm As Boolean)
    If useEm Then
        chkDDate = 1
    Else
        chkDDate = 0
    End If
End Property
Property Let UseBookingDates(useEm As Boolean)
    If useEm Then
        chkBDate = 1
    Else
        chkBDate = 0
    End If
End Property
Property Let MinimumDates(minDate As Long)
    spinRange.Min = CInt(minDate)
End Property
Property Let MaximumDates(maxDate As Long)
    spinRange.Max = CInt(maxDate)
End Property
Property Let NumberOfDates(numDates As Long)
    spinRange.Value = CInt(numDates)
    ShowControls
    SetDates
End Property
Property Get NumberOfDates() As Long
    NumberOfDates = spinRange.Value
    SetDates
End Property
Property Let BookingDateStart(startingDate As Date)
    StartBDate = startingDate
    SBDate(0) = startingDate
    SetDates
End Property
Property Get BookingDateStart() As Date
    BookingDateStart = StartBDate
End Property
Property Let DepartureDateStart(startingDate As Date)
    StartDDate = startingDate
    SDDate(0) = startingDate
    SetDates
End Property
Property Get DepartureDateStart() As Date
    DepartureDateStart = StartDDate
End Property
Property Get BookingStartDate(dateIdx As Long) As String
    BookingStartDate = Format(SBDate(CInt(dateIdx)), "yyyy-mm-dd")
End Property
Property Get BookingEndDate(dateIdx As Long) As String
    BookingEndDate = Format(EBDate(CInt(dateIdx)), "yyyy-mm-dd")
End Property
Property Get DepartureStartDate(dateIdx As Long) As String
    DepartureStartDate = Format(SDDate(CInt(dateIdx)), "yyyy-mm-dd")
End Property
Property Get DepartureEndDate(dateIdx As Long) As String
    DepartureEndDate = Format(EDDate(CInt(dateIdx)), "yyyy-mm-dd")
End Property
Property Get BookingStartDates(fldDelim As String) As String
    Dim x       As String
    Dim i       As Integer
    
    x = ""
    If chkBDate = 1 Then
        For i = SBDate.lBound To SBDate.UBound
            If i > 0 Then x = x & fldDelim
            x = x & Format(SBDate(i), "yyyy-mm-dd")
        Next i
    End If
    BookingStartDates = x
    
End Property
Property Get BookingEndDates(fldDelim As String) As String
    Dim x       As String
    Dim i       As Integer
    
    x = ""
    If chkBDate = 1 Then
        For i = EBDate.lBound To EBDate.UBound
            If i > 0 Then x = x & fldDelim
            x = x & Format(EBDate(i), "yyyy-mm-dd")
        Next i
    End If
    BookingEndDates = x
    
End Property
Property Get DepartureStartDates(fldDelim As String) As String
    Dim x       As String
    Dim i       As Integer
    
    x = ""
    If chkDDate = 1 Then
        For i = SDDate.lBound To SDDate.UBound
            If i > 0 Then x = x & fldDelim
            x = x & Format(SDDate(i), "yyyy-mm-dd")
        Next i
    End If
    DepartureStartDates = x
    
End Property
Property Get DepartureEndDates(fldDelim As String) As String
    Dim x       As String
    Dim i       As Integer
    
    x = ""
    If chkDDate = 1 Then
        For i = EDDate.lBound To EDDate.UBound
            If i > 0 Then x = x & fldDelim
            x = x & Format(EDDate(i), "yyyy-mm-dd")
        Next i
    End If
    DepartureEndDates = x
    
End Property

'=================================================================

Private Sub chkBDate_Click()
    SetEnabled
End Sub
Private Sub chkDDate_Click()
    SetEnabled
End Sub
Private Sub UserControl_Initialize()
    
    Dim d       As Date
    Dim Y       As Long
    Dim m       As Long
    
    On Error Resume Next
    
    Y = Year(Date)
    m = Month(Date)
    m = m - 1
    If m < 1 Then
        Y = Y - 1
        m = 12
    End If
    d = CDate(Format(Y, "0000") & "-" & Format(m, "00") & "-01")
    StartBDate = d
    StartDDate = d
    SBDate(0) = d
    SDDate(0) = d
    m = m + 1
    If m > 12 Then
        m = 1
        Y = Y + 1
    End If
    d = CDate(Format(Y, "0000") & "-" & Format(m, "00") & "-01")
    d = DateAdd("d", -1, d)
    EBDate(0) = d
    EDDate(0) = d
    
    txtNumOf = 1
    spinRange.Value = 1
    txtPrdNum(0) = 1
    chkLock(0) = 0
    chkBDate = 1
    chkDDate = 1
    
    With lstDType
        .clear
        .AddItem "Monthly/Year"
        .AddItem "Monthly/Month"
        .AddItem "Weekly/Year"
        .AddItem "Weekly/Week"
        .AddItem "Quarterly/Year"
        .AddItem "Quarterly/Quarter"
        .AddItem "Year/Year"
        .ListIndex = 0
    End With
    SetDates
End Sub
Private Sub lstDType_Click()
    SetDates
End Sub
Private Sub spinRange_Change()
    On Error Resume Next
    txtNumOf = spinRange.Value
    ShowControls
    SetDates
End Sub
Private Sub StartDDate_Change()
    StartDDate_Click
End Sub
Private Sub StartBDate_Change()
    StartBDate_Click
End Sub
Private Sub StartDDate_Click()
    On Error Resume Next
    SDDate(0) = StartDDate
    SetDates
End Sub
Private Sub StartBDate_Click()
    On Error Resume Next
    SBDate(0) = StartBDate
    SetDates
End Sub
Private Sub txtNumOf_KeyPress(KeyAscii As Integer)
    If KeyAscii <> 13 And KeyAscii <> 8 Then
        If KeyAscii < 47 Or KeyAscii > 58 Then KeyAscii = 0
    End If
End Sub
Private Sub ShowControls()
    Dim i       As Integer
    Dim c       As Integer
    Dim tb      As TextBox
    Dim dp      As DTPicker
    
    On Error Resume Next
    
    c = txtPrdNum.count
    Do Until c < 2
        i = txtPrdNum.UBound
        Unload txtPrdNum(i)
        Unload SBDate(i)
        Unload EBDate(i)
        Unload SDDate(i)
        Unload EDDate(i)
        Unload chkLock(i)
        c = txtPrdNum.count
    Loop
    
    For i = 1 To txtNumOf - 1
        Load txtPrdNum(i)
        txtPrdNum(i).width = txtPrdNum(0).width
        txtPrdNum(i).height = txtPrdNum(0).height
        txtPrdNum(i).Left = txtPrdNum(0).Left
        txtPrdNum(i).Top = txtPrdNum(0).Top + (txtPrdNum(0).height + 50) * i
        txtPrdNum(i).Text = i + 1
        txtPrdNum(i).Visible = True
        txtPrdNum(i).enabled = False
        
        Load SBDate(i)
        SBDate(i).width = SBDate(0).width
        SBDate(i).height = SBDate(0).height
        SBDate(i).Left = SBDate(0).Left
        SBDate(i).Top = txtPrdNum(i).Top
        SBDate(i).Visible = True
        If chkBDate = 1 Then
            SBDate(i).enabled = True
        Else
            SBDate(i).enabled = False
        End If
        
        Load EBDate(i)
        EBDate(i).width = EBDate(0).width
        EBDate(i).height = EBDate(0).height
        EBDate(i).Left = EBDate(0).Left
        EBDate(i).Top = txtPrdNum(i).Top
        EBDate(i).Visible = True
        If chkBDate = 1 Then
            EBDate(i).enabled = True
        Else
            EBDate(i).enabled = False
        End If
        
        Load SDDate(i)
        SDDate(i).width = SDDate(0).width
        SDDate(i).height = SDDate(0).height
        SDDate(i).Left = SDDate(0).Left
        SDDate(i).Top = txtPrdNum(i).Top
        SDDate(i).Visible = True
        
        Load EDDate(i)
        EDDate(i).width = EDDate(0).width
        EDDate(i).height = EDDate(0).height
        EDDate(i).Left = EDDate(0).Left
        EDDate(i).Top = txtPrdNum(i).Top
        EDDate(i).Visible = True
        
        Load chkLock(i)
        chkLock(i).width = chkLock(0).width
        chkLock(i).height = chkLock(0).height
        chkLock(i).Left = chkLock(0).Left
        chkLock(i).Top = txtPrdNum(i).Top
        chkLock(i) = 0
        chkLock(i).Visible = True
        
    Next i
End Sub
Private Sub SetEnabled()
    Dim i   As Integer
    Dim bc  As Long
    Dim dc  As Long
    
    dc = intNullToZero(chkDDate.Value)
    bc = intNullToZero(chkBDate.Value)
    If dc = 1 Then
        StartDDate.enabled = True
        lblDD(0).enabled = True
        lblDD(1).enabled = True
    Else
        StartDDate.enabled = False
        lblDD(0).enabled = False
        lblDD(1).enabled = False
    End If
    
    If bc = 1 Then
        StartBDate.enabled = True
        lblBD(0).enabled = True
        lblBD(1).enabled = True
    Else
        StartBDate.enabled = False
        lblBD(0).enabled = False
        lblBD(1).enabled = False
    End If
    
    For i = txtPrdNum.lBound To txtPrdNum.UBound
        If dc = 1 Then
            SDDate(i).enabled = True
            EDDate(i).enabled = True
        Else
            SDDate(i).enabled = False
            EDDate(i).enabled = False
        End If
        If bc = 1 Then
            SBDate(i).enabled = True
            EBDate(i).enabled = True
        Else
            SBDate(i).enabled = False
            EBDate(i).enabled = False
        End If
    Next i
End Sub
Private Sub SetDates()

    Dim sd(0 To 1)          As Date
    Dim ed(0 To 1)          As Date
    Dim intvl               As String
    Dim pintvl              As String
    Dim i                   As Integer
    Dim cl                  As Long
    
    On Error Resume Next
    
    Select Case lstDType.ListIndex
        Case 0, 2, 4
            intvl = "yyyy"
        Case 1
            intvl = "m"
        Case 3
            intvl = "ww"
        Case 5
            intvl = "q"
        Case 6
            intvl = "yyyy"
    End Select
    Select Case lstDType.ListIndex
        Case 0, 1
            pintvl = "m"
        Case 2, 3
            pintvl = "ww"
        Case 4, 5
            pintvl = "q"
        Case 6
            pintvl = "yyyy"
    End Select
    
    cl = intNullToZero(chkLock(0).Value)
    If cl <> 1 Then
        sd(0) = StartBDate
        sd(1) = StartDDate
        ed(0) = DateAdd("d", -1, DateAdd(pintvl, 1, sd(0)))
        ed(1) = DateAdd("d", -1, DateAdd(pintvl, 1, sd(1)))
        EBDate(0) = ed(0)
        EDDate(0) = ed(1)
    End If
    
    For i = 1 To txtNumOf - 1
        sd(0) = DateAdd(intvl, -1, sd(0))
        sd(1) = DateAdd(intvl, -1, sd(1))
        ed(0) = DateAdd(intvl, -1, ed(0))
        ed(1) = DateAdd(intvl, -1, ed(1))
        cl = intNullToZero(chkLock(i).Value)
        If cl <> 1 Then
            SBDate(i) = sd(0)
            SDDate(i) = sd(1)
            EBDate(i) = ed(0)
            EDDate(i) = ed(1)
        End If
    Next i
    
End Sub
