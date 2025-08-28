VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmTrialBal 
   Caption         =   "Trial Balance"
   ClientHeight    =   2835
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4740
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmTrialBal.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   2835
   ScaleWidth      =   4740
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdPrint 
      Caption         =   "Print Report"
      Height          =   375
      Left            =   3120
      TabIndex        =   12
      Top             =   2160
      Width           =   1335
   End
   Begin VB.ComboBox cmbCoy 
      Height          =   315
      Left            =   1560
      TabIndex        =   1
      Top             =   120
      Width           =   2895
   End
   Begin VB.ComboBox cmbFYR 
      Height          =   315
      Left            =   1560
      TabIndex        =   0
      Top             =   480
      Width           =   975
   End
   Begin MSComCtl2.DTPicker SDate 
      Height          =   315
      Index           =   0
      Left            =   1560
      TabIndex        =   4
      Top             =   1200
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   556
      _Version        =   393216
      Format          =   53411841
      CurrentDate     =   37909
   End
   Begin MSComCtl2.DTPicker EDate 
      Height          =   315
      Index           =   0
      Left            =   3120
      TabIndex        =   5
      Top             =   1200
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   556
      _Version        =   393216
      Format          =   53411841
      CurrentDate     =   37909
   End
   Begin MSComCtl2.DTPicker SDate 
      Height          =   315
      Index           =   1
      Left            =   1560
      TabIndex        =   8
      Top             =   1560
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   556
      _Version        =   393216
      Format          =   53411841
      CurrentDate     =   37909
   End
   Begin MSComCtl2.DTPicker EDate 
      Height          =   315
      Index           =   1
      Left            =   3120
      TabIndex        =   9
      Top             =   1560
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   556
      _Version        =   393216
      Format          =   53411841
      CurrentDate     =   37909
   End
   Begin VB.Label Label2 
      Caption         =   "End Date"
      Height          =   255
      Index           =   3
      Left            =   3120
      TabIndex        =   11
      Top             =   840
      Width           =   975
   End
   Begin VB.Label Label2 
      Caption         =   "Year to Date"
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   10
      Top             =   1560
      Width           =   1335
   End
   Begin VB.Label Label2 
      Caption         =   "Start Date"
      Height          =   255
      Index           =   1
      Left            =   1560
      TabIndex        =   7
      Top             =   840
      Width           =   975
   End
   Begin VB.Label Label2 
      Caption         =   "Month to Date"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   6
      Top             =   1200
      Width           =   1335
   End
   Begin VB.Label Label1 
      Caption         =   "Company"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   855
   End
   Begin VB.Label Label1 
      Caption         =   "Financial Year"
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   2
      Top             =   480
      Width           =   1215
   End
End
Attribute VB_Name = "frmTrialBal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdPrint_Click()
    PrintTrialBal
End Sub
Private Sub Form_Load()
    LoadCoy
End Sub
Private Sub cmbCoy_Click()
    LoadFYR
End Sub
Private Sub cmbFYR_Click()
    SetFYRDates
End Sub
Private Sub LoadCoy()
    Dim rs      As ADODB.Recordset
    Dim x       As String
    
    On Error GoTo GB_ERR
    
    x = "select CoyCode,CoyName from GLCoyCodes order by CoyCode"
    Set rs = New ADODB.Recordset
    rs.Open x, gSTDB, adOpenForwardOnly, adLockReadOnly
    Me.cmbCoy.clear
    With rs
        Do Until .EOF
            Me.cmbCoy.AddItem ![CoyCode] & " - " & ![CoyName]
            .MoveNext
        Loop
    End With
    rs.Close
    Set rs = Nothing
GB_END:
    Exit Sub
GB_ERR:
    Ehandler Err.Number, Err.Description
    GoTo GB_END
End Sub
Private Sub LoadFYR()
    Dim rs      As ADODB.Recordset
    Dim x       As String
    Dim c       As String
    Dim i       As Long
    
    On Error GoTo GB_ERR
    
    i = InStr(1, Me.cmbCoy, " - ") - 1
    c = Left$(Me.cmbCoy, i)
    x = "select FYR from FinancialYears " & _
        "where coy='" & c & "' " & _
        "order by StartDate"
    Set rs = New ADODB.Recordset
    rs.Open x, gSTDB, adOpenForwardOnly, adLockReadOnly
    Me.cmbFYR.clear
    With rs
        Do Until .EOF
            Me.cmbFYR.AddItem ![fyr]
            .MoveNext
        Loop
    End With
    rs.Close
    Set rs = Nothing
GB_END:
    Exit Sub
GB_ERR:
    Ehandler Err.Number, Err.Description
    GoTo GB_END
End Sub
Private Sub SetFYRDates()
    Dim rs      As ADODB.Recordset
    Dim x       As String
    Dim i       As Long
    Dim c       As String
    
    On Error Resume Next
    
    i = InStr(1, Me.cmbCoy, " - ") - 1
    c = Left$(Me.cmbCoy, i)
    x = "select StartDate,EndDate from FinancialYears " & _
        "where coy='" & c & "' and FYR='" & Me.cmbFYR & "'"
    Set rs = New ADODB.Recordset
    rs.Open x, gSTDB, adOpenForwardOnly, adLockReadOnly
    With rs
        If Not .EOF Then
            Me.SDate(0).Value = ![startdate]
            Me.EDate(0).Value = ![endDate]
            Me.SDate(1).Value = ![startdate]
            Me.EDate(1).Value = ![endDate]
        End If
    End With
    rs.Close
    Set rs = Nothing
End Sub
Private Sub SDate_Change(Index As Integer)
    Dim m   As Long
    Dim Y   As Long
    Dim d   As Date
    On Error Resume Next
    If Index = 0 Then
        m = Month(Me.SDate(0))
        Y = Year(Me.SDate(0))
        m = m + 1
        If m > 12 Then
            Y = Y + 1
            m = 1
        End If
        d = CDate(Y & "-" & Format(m, "00") & "-01")
        d = DateAdd("d", -1, d)
        Me.EDate(0).Value = d
    End If
End Sub
Private Sub PrintTrialBal()

    Dim rs          As ADODB.Recordset
    Dim rpt0        As rptTrialBalance
    Dim x           As String
    Dim p           As String
    Dim c           As String
    Dim i           As Long
    
    On Error GoTo RR_NBG
    
    i = InStr(1, Me.cmbCoy, " - ") - 1
    c = Left$(Me.cmbCoy, i)
    Set rs = New ADODB.Recordset
    gSTDB.Execute "truncate table wrkTrialBal"
    rs.Open "select * from wrkTrialBal where id=-1", _
                gSTDB, adOpenDynamic, adLockOptimistic
    With rs
        .AddNew
        ![id] = 1
        ![coy] = c
        ![fyr] = Me.cmbFYR
        ![pST] = Me.SDate(0)
        ![pEN] = Me.EDate(0)
        ![yST] = Me.SDate(1)
        ![yEN] = Me.EDate(1)
        .Update
        .Close
    End With
    Set rs = Nothing
    
    p = "Month to date from " & Format(Me.SDate(0), "ddmmmyyyy") & _
        " to " & Format(Me.EDate(0), "ddmmmyyyy") & vbCrLf & _
        "Year to date from " & Format(Me.SDate(1), "ddmmmyyyy") & _
        " to " & Format(Me.EDate(1), "ddmmmyyyy")
    c = Me.cmbCoy & " Financial Year=" & Me.cmbFYR
    With SpacetrackDE
        If .rsTBal.state = adStateOpen Then .rsTBal.Close
    End With

    Set rpt0 = New rptTrialBalance
    rpt0.Sections("ReportHeader").Controls("lblCoyName").Caption = c
    rpt0.Sections("ReportHeader").Controls("lblPars").Caption = p
    rpt0.Show

    GoTo RR_END
    
RR_END:
    On Error Resume Next
    SetMousePointer vb6Normal
    Exit Sub
    
RR_NBG:
    Ehandler Err.Number, Err.Description
    GoTo RR_END
End Sub

