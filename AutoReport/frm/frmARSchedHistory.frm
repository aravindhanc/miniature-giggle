VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmARSchedHistory 
   Caption         =   "History"
   ClientHeight    =   3240
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10965
   Icon            =   "frmARSchedHistory.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   3240
   ScaleWidth      =   10965
   Begin VB.PictureBox pbox1 
      Align           =   1  'Align Top
      Height          =   855
      Left            =   0
      ScaleHeight     =   795
      ScaleWidth      =   10905
      TabIndex        =   1
      Top             =   0
      Width           =   10965
      Begin VB.TextBox txtFire 
         BackColor       =   &H0000FFFF&
         Height          =   285
         Left            =   2280
         TabIndex        =   9
         Top             =   240
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.CommandButton cmdRefresh 
         Height          =   375
         Left            =   5280
         Picture         =   "frmARSchedHistory.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   6
         ToolTipText     =   "Refresh"
         Top             =   120
         Width           =   375
      End
      Begin VB.Frame frameViewOrder 
         Caption         =   "View Order"
         Height          =   615
         Left            =   2400
         TabIndex        =   2
         Top             =   0
         Width           =   2775
         Begin VB.OptionButton optHistOrder 
            Caption         =   "Report"
            Height          =   255
            Index           =   2
            Left            =   1800
            TabIndex        =   5
            Top             =   240
            Width           =   855
         End
         Begin VB.OptionButton optHistOrder 
            Caption         =   "Date"
            Height          =   255
            Index           =   1
            Left            =   960
            TabIndex        =   4
            Top             =   240
            Width           =   735
         End
         Begin VB.OptionButton optHistOrder 
            Caption         =   "Job"
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   3
            Top             =   240
            Width           =   735
         End
      End
      Begin MSAdodcLib.Adodc dcHist 
         Height          =   330
         Left            =   120
         Top             =   120
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   582
         ConnectMode     =   0
         CursorLocation  =   3
         IsolationLevel  =   -1
         ConnectionTimeout=   15
         CommandTimeout  =   30
         CursorType      =   3
         LockType        =   3
         CommandType     =   8
         CursorOptions   =   0
         CacheSize       =   50
         MaxRecords      =   0
         BOFAction       =   0
         EOFAction       =   0
         ConnectStringType=   1
         Appearance      =   1
         BackColor       =   -2147483643
         ForeColor       =   -2147483640
         Orientation     =   0
         Enabled         =   -1
         Connect         =   ""
         OLEDBString     =   ""
         OLEDBFile       =   ""
         DataSourceName  =   ""
         OtherAttributes =   ""
         UserName        =   ""
         Password        =   ""
         RecordSource    =   ""
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _Version        =   393216
      End
      Begin MSComCtl2.DTPicker dtpStartDate 
         Height          =   315
         Left            =   5760
         TabIndex        =   7
         Top             =   360
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         Format          =   22806529
         CurrentDate     =   37725
      End
      Begin VB.Label lblQStatus 
         Caption         =   "Queue is running"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   7320
         TabIndex        =   10
         Top             =   120
         Width           =   3375
      End
      Begin VB.Label Label2 
         Caption         =   "Start Date"
         Height          =   255
         Left            =   5760
         TabIndex        =   8
         Top             =   120
         Width           =   855
      End
   End
   Begin MSDataGridLib.DataGrid grdHist 
      Align           =   1  'Align Top
      Bindings        =   "frmARSchedHistory.frx":058C
      Height          =   1215
      Left            =   0
      TabIndex        =   0
      Top             =   855
      Width           =   10965
      _ExtentX        =   19341
      _ExtentY        =   2143
      _Version        =   393216
      AllowUpdate     =   0   'False
      Appearance      =   0
      BorderStyle     =   0
      ForeColor       =   16512
      HeadLines       =   1
      RowHeight       =   15
      RowDividerStyle =   0
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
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
End
Attribute VB_Name = "frmARSchedHistory"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    Me.dtpStartDate.Value = Date
    Me.optHistOrder(0) = True
    UpdateHistory
End Sub
Private Sub Form_Unload(Cancel As Integer)
    If IsLoaded("mdiARScheduler") Then
        mdiARScheduler.menVwHist.Checked = False
    End If
End Sub
Private Sub cmdRefresh_Click()
    UpdateHistory
End Sub
Private Sub dcHist_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
    On Error Resume Next
    Me.dcHist.Caption = Me.dcHist.Recordset.AbsolutePosition & " of " & hCount
End Sub
Private Sub Form_Resize()
    On Error Resume Next
    Me.grdHist.Height = Me.Height - (Me.grdHist.Top + 550)
    SetHistQWidths
End Sub
Private Sub optHistOrder_Click(Index As Integer)
    UpdateHistory
End Sub
Private Sub UpdateHistory()

    Dim rs              As ADODB.Recordset
    Dim rsSQL           As String
    Dim rsOpen          As Boolean
    
    Dim x               As String
    Dim t               As String
    Dim l               As Long
    Dim i               As Integer
    Dim osp             As Integer
    
    On Error Resume Next
    
    rsOpen = False
    hCount = 0
    osp = Screen.MousePointer
    Me.cmdRefresh.SetFocus
    
    On Error GoTo UH_ERR
    UpdateQStatCaption 0
    
    rsSQL = "select arhst_run_date as RunTime, " & _
            "RunStatus, " & _
            "arjob_id as JobID, " & _
            "arhst_run_msg as Narrative, " & _
            "RunTime as Elapsed, " & _
            "arjob_desc as JobName, " & _
            "arpt_desc as ReportName " & _
            "from vw_AR_ViewRunHistory where arhst_run_date >=convert(datetime,'" & _
            Format(Me.dtpStartDate, "yyyy-mm-dd 00:00:00") & "',102) "
    If Me.optHistOrder(0) Then rsSQL = rsSQL & "order by arjob_id, arhst_run_date"
    If Me.optHistOrder(1) Then rsSQL = rsSQL & "order by arhst_run_date"
    If Me.optHistOrder(2) Then rsSQL = rsSQL & "order by arpt_desc, arhst_run_date"
    
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gADOconn, adOpenStatic, adLockReadOnly
    rsOpen = True
    With rs
        If Not .EOF Then
            .MoveLast
            hCount = .RecordCount
            .MoveFirst
        End If
    End With
    On Error Resume Next
    Set Me.dcHist.Recordset = rs
    Me.dcHist.Caption = Me.dcHist.Recordset.AbsolutePosition & " of " & hCount
    Me.grdHist.Refresh
    SetHistQWidths
    
UH_END:
    On Error Resume Next
    Screen.MousePointer = osp
    Exit Sub
UH_ERR:
    EHandlerADO Err.Number, Err.Description
    GoTo UH_END
End Sub
Private Sub SetHistQWidths()
    Dim i           As Integer
    Dim w           As Long
    On Error Resume Next
    With Me.grdHist
        If .Columns.Count = 7 Then
            .Columns(0).Width = 1450
            .Columns(0).NumberFormat = gcGridTimeFmt
            .Columns(1).Width = 1200
            .Columns(2).Width = 800
            .Columns(3).Width = 2000
            .Columns(4).Width = 1200
            .Columns(5).Width = 1200
            w = 0
            For i = 0 To 5
                w = w + .Columns(i).Width
            Next i
            w = .Width - (w + 450)
            If w < 300 Then w = 900
            .Columns(6).Width = w
        End If
    End With
End Sub
Private Sub txtFire_Change()
    UpdateHistory
End Sub
