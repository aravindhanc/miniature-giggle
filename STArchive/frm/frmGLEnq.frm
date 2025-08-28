VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmGLEnq 
   Caption         =   "General Ledger Enquiry"
   ClientHeight    =   3450
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8670
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmGLEnq.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   3450
   ScaleWidth      =   8670
   StartUpPosition =   3  'Windows Default
   Begin MSDataGridLib.DataGrid DBGrid1 
      Align           =   1  'Align Top
      Height          =   1815
      Left            =   0
      TabIndex        =   11
      Top             =   1455
      Width           =   8670
      _ExtentX        =   15293
      _ExtentY        =   3201
      _Version        =   393216
      HeadLines       =   1
      RowHeight       =   15
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3081
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3081
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin VB.PictureBox pbox1 
      Align           =   1  'Align Top
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1455
      Left            =   0
      ScaleHeight     =   1395
      ScaleWidth      =   8610
      TabIndex        =   0
      Top             =   0
      Width           =   8670
      Begin VB.CommandButton cmdPrint 
         Caption         =   "Print"
         Height          =   375
         Left            =   7440
         TabIndex        =   18
         Top             =   360
         Width           =   1095
      End
      Begin VB.TextBox txtTotD 
         Alignment       =   1  'Right Justify
         ForeColor       =   &H00800000&
         Height          =   285
         Left            =   5640
         Locked          =   -1  'True
         TabIndex        =   15
         Top             =   1080
         Width           =   1500
      End
      Begin VB.TextBox txtTotC 
         Alignment       =   1  'Right Justify
         ForeColor       =   &H00008000&
         Height          =   285
         Left            =   7080
         Locked          =   -1  'True
         TabIndex        =   13
         Top             =   1080
         Width           =   1500
      End
      Begin VB.CommandButton cmdShow 
         Caption         =   "Display"
         Height          =   375
         Left            =   6000
         TabIndex        =   12
         Top             =   360
         Width           =   1095
      End
      Begin VB.ComboBox cmbFYR 
         Height          =   315
         Left            =   1080
         TabIndex        =   9
         Top             =   360
         Width           =   975
      End
      Begin VB.ComboBox cmbAcct 
         Height          =   315
         Left            =   2040
         TabIndex        =   3
         Top             =   360
         Width           =   3735
      End
      Begin VB.ComboBox cmbCoy 
         Height          =   315
         Left            =   120
         TabIndex        =   2
         Top             =   360
         Width           =   975
      End
      Begin MSComCtl2.DTPicker SDate 
         Height          =   315
         Left            =   2040
         TabIndex        =   1
         Top             =   720
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         _Version        =   393216
         Format          =   54984705
         CurrentDate     =   37909
      End
      Begin MSComCtl2.DTPicker EDate 
         Height          =   315
         Left            =   4440
         TabIndex        =   4
         Top             =   720
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         _Version        =   393216
         Format          =   54984705
         CurrentDate     =   37909
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Credit"
         Height          =   255
         Index           =   3
         Left            =   7680
         TabIndex        =   17
         Top             =   840
         Width           =   855
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Debit"
         Height          =   255
         Index           =   2
         Left            =   6240
         TabIndex        =   16
         Top             =   840
         Width           =   855
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Total of transactions for this period="
         Height          =   255
         Index           =   2
         Left            =   2760
         TabIndex        =   14
         Top             =   1080
         Width           =   2775
      End
      Begin VB.Label Label1 
         Caption         =   "Fin Year"
         Height          =   255
         Index           =   1
         Left            =   1080
         TabIndex        =   10
         Top             =   120
         Width           =   855
      End
      Begin VB.Label Label3 
         Caption         =   "Account"
         Height          =   255
         Left            =   2040
         TabIndex        =   8
         Top             =   120
         Width           =   855
      End
      Begin VB.Label Label1 
         Caption         =   "Company"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   7
         Top             =   120
         Width           =   855
      End
      Begin VB.Label Label2 
         Caption         =   "Start Date"
         Height          =   255
         Index           =   0
         Left            =   1080
         TabIndex        =   6
         Top             =   720
         Width           =   975
      End
      Begin VB.Label Label2 
         Caption         =   "End Date"
         Height          =   255
         Index           =   1
         Left            =   3480
         TabIndex        =   5
         Top             =   720
         Width           =   975
      End
   End
End
Attribute VB_Name = "frmGLEnq"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim WithEvents datGL        As ADODB.Recordset
Attribute datGL.VB_VarHelpID = -1

Private Sub cmbCoy_Click()
    LoadFYR
    LoadAccounts
End Sub
Private Sub cmbFYR_Click()
    SetFYRDates
End Sub
Private Sub cmdPrint_Click()
    Dim x       As String
    Dim r       As String
    Dim rpt     As rptGLEnq
    Dim l       As Long
    Dim p       As Long
    Dim v       As String
    Dim i       As Long
    
    i = InStr(1, Me.cmbAcct, " - ")
    If i > 0 Then
        v = Left$(Me.cmbAcct, i - 1)
    Else
        v = ""
    End If
    
    x = "Coy=" & Me.cmbCoy & ", Account: " & Me.cmbAcct & ", Fin Year=" & Me.cmbFYR & vbCrLf & _
        "Transactions between " & _
        Format(Me.SDate, "ddmmmyyyy") & " and " & _
        Format(Me.EDate, "ddmmmyyyy")
    With SpacetrackDE
        If .rsGLEnq.state = adStateOpen Then .rsGLEnq.Close
        r = "SELECT * from GLTransactions WHERE "
        r = r & "(coycode = '" & Me.cmbCoy & "') AND (jnldate BETWEEN '" & _
            Format(Me.SDate, "yyyy-mm-dd") & "' AND '" & _
            Format(Me.EDate, "yyyy-mm-dd") & "') AND " & _
            "(acct = '" & v & "') AND " & _
            "(finyr='" & Me.cmbFYR & "')"
        .rsGLEnq.Source = r
        .Commands("GLEnq").CommandText = r
    End With
    Set rpt = New rptGLEnq
    With rpt
        .Sections("PageHeader").Controls("lblPars").Caption = x
        .Orientation = rptOrientLandscape
        .Refresh
        .Show
    End With
End Sub
Private Sub cmdShow_Click()
    ShowTrans
End Sub
Private Sub Form_Load()
    LoadCoy
End Sub
Private Sub LoadCoy()
    Dim rs      As ADODB.Recordset
    Dim x       As String
    
    On Error GoTo GB_ERR
    
    x = "select CoyCode from GLCoyCodes order by CoyCode"
    Set rs = New ADODB.Recordset
    rs.Open x, gSTDB, adOpenForwardOnly, adLockReadOnly
    Me.cmbCoy.clear
    With rs
        Do Until .EOF
            Me.cmbCoy.AddItem ![CoyCode]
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
    
    On Error GoTo GB_ERR
    
    x = "select FYR from FinancialYears " & _
        "where coy='" & Me.cmbCoy & "' " & _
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
Private Sub LoadAccounts()
    Dim rs      As ADODB.Recordset
    Dim x       As String
    
    On Error GoTo GB_ERR
    
    x = "select Acct,AcctDesc from ChartOfAccounts " & _
        "where coycode='" & Me.cmbCoy & "' " & _
        "order by Acct"
    Set rs = New ADODB.Recordset
    rs.Open x, gSTDB, adOpenForwardOnly, adLockReadOnly
    Me.cmbAcct.clear
    With rs
        Do Until .EOF
            Me.cmbAcct.AddItem ![ACCT] & " - " & ![AcctDesc]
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
    
    On Error Resume Next
    
    x = "select StartDate,EndDate from FinancialYears " & _
        "where coy='" & Me.cmbCoy & "' and FYR='" & Me.cmbFYR & "'"
    Set rs = New ADODB.Recordset
    rs.Open x, gSTDB, adOpenForwardOnly, adLockReadOnly
    With rs
        If Not .EOF Then
            Me.SDate.Value = ![startdate]
            Me.EDate.Value = ![endDate]
        End If
    End With
    rs.Close
    Set rs = Nothing
End Sub
Private Sub Form_Resize()
    On Error Resume Next
    If Me.width < 8790 Then Me.width = 8790
    Me.DBGrid1.height = Me.height - (Me.pBox1.height + 450)
End Sub
Private Sub ShowTrans()
    Dim x           As String
    Dim t           As String
    Dim i           As Long
    Dim l           As Long
    Dim p           As Long
    Dim totd        As Double
    Dim totc        As Double
    Dim osp         As VB6MousePointer
    
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    On Error GoTo GB_ERR
    
    totc = 0#
    totd = 0#
    i = InStr(1, Me.cmbAcct, " - ")
    If i > 0 Then
        x = Left$(Me.cmbAcct, i - 1)
    Else
        x = ""
    End If
    t = "select JnlDate,TrxSource,TrxRef,DRAmt,CRAmt " & _
        "from GLTransactions where coycode='" & Me.cmbCoy & "' " & _
        "and jnldate between '" & Format(Me.SDate, "yyyy-mm-dd") & "' and '" & _
        Format(Me.EDate, "yyyy-mm-dd") & "' and " & _
        "FinYR='" & Me.cmbFYR & "' and " & _
        "Acct='" & x & "'"
    Set datGL = New ADODB.Recordset
    datGL.Open t, gSTDB, adOpenStatic, adLockReadOnly
    With datGL
        Do Until .EOF
            totd = totd + dblNullToZero(![DRAmt])
            totc = totc + dblNullToZero(![CRAmt])
            .MoveNext
        Loop
    End With
    Set Me.DBGrid1.DataSource = datGL
    Me.txtTotC = Format(totc, "Currency")
    Me.txtTotD = Format(totd, "Currency")
    SetColWidths
GB_END:
    SetMousePointer osp
    Exit Sub
GB_ERR:
    Ehandler Err.Number, Err.Description
    GoTo GB_END
End Sub
Private Sub DBGrid1_ColResize(ByVal ColIndex As Integer, Cancel As Integer)
    Dim i   As Long
    i = Me.DBGrid1.Columns(ColIndex).width
End Sub
Private Sub SetColWidths()
    With Me.DBGrid1
        If .Columns.Count = 5 Then
            .Columns(0).width = 990
            .Columns(1).width = 1200
            .Columns(2).width = 3150
            .Columns(3).width = 1500
            .Columns(4).width = 1500
            .Columns(3).NumberFormat = "Currency"
            .Columns(4).NumberFormat = "Currency"
        End If
    End With
End Sub
