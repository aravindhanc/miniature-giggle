VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form frmAutoRptAllQueues 
   Caption         =   "Queue Display"
   ClientHeight    =   5235
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9195
   LinkTopic       =   "Form1"
   ScaleHeight     =   5235
   ScaleWidth      =   9195
   Begin VB.PictureBox pBox1 
      Align           =   1  'Align Top
      Height          =   615
      Left            =   0
      ScaleHeight     =   555
      ScaleWidth      =   9135
      TabIndex        =   1
      Top             =   0
      Width           =   9195
      Begin VB.CommandButton cmdJobButton 
         Height          =   375
         Index           =   3
         Left            =   3600
         Picture         =   "frmAutoRptAllQueues.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   9
         ToolTipText     =   "Change start time"
         Top             =   120
         Width           =   375
      End
      Begin VB.CommandButton cmdJobButton 
         Height          =   375
         Index           =   5
         Left            =   4560
         Picture         =   "frmAutoRptAllQueues.frx":018A
         Style           =   1  'Graphical
         TabIndex        =   8
         ToolTipText     =   "Cancel Job"
         Top             =   120
         Width           =   375
      End
      Begin VB.CommandButton cmdJobButton 
         Height          =   375
         Index           =   0
         Left            =   2160
         Picture         =   "frmAutoRptAllQueues.frx":05CC
         Style           =   1  'Graphical
         TabIndex        =   7
         ToolTipText     =   "Refresh"
         Top             =   120
         Width           =   375
      End
      Begin VB.CommandButton cmdJobButton 
         Height          =   375
         Index           =   2
         Left            =   3120
         Picture         =   "frmAutoRptAllQueues.frx":0716
         Style           =   1  'Graphical
         TabIndex        =   6
         ToolTipText     =   "Un-hold or release job"
         Top             =   120
         Width           =   375
      End
      Begin VB.CommandButton cmdJobButton 
         Height          =   375
         Index           =   1
         Left            =   2640
         Picture         =   "frmAutoRptAllQueues.frx":0B98
         Style           =   1  'Graphical
         TabIndex        =   5
         ToolTipText     =   "Place job on hold"
         Top             =   120
         Width           =   375
      End
      Begin VB.CommandButton cmdJobButton 
         Height          =   375
         Index           =   4
         Left            =   4080
         Picture         =   "frmAutoRptAllQueues.frx":101A
         Style           =   1  'Graphical
         TabIndex        =   4
         ToolTipText     =   "Change Priority"
         Top             =   120
         Width           =   375
      End
      Begin VB.ComboBox cmbQueue 
         Height          =   315
         Left            =   6240
         TabIndex        =   2
         Top             =   120
         Width           =   2775
      End
      Begin MSAdodcLib.Adodc dcIQueue 
         Height          =   375
         Left            =   0
         Top             =   120
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   661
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
         ForeColor       =   4194304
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
         Caption         =   "dcIQueue"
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
      Begin VB.Label Label1 
         Caption         =   "Batch Queue"
         Height          =   255
         Index           =   26
         Left            =   5040
         TabIndex        =   3
         Top             =   120
         Width           =   975
      End
   End
   Begin MSDataGridLib.DataGrid grdQ 
      Bindings        =   "frmAutoRptAllQueues.frx":1164
      Height          =   4335
      Left            =   0
      TabIndex        =   0
      Top             =   720
      Width           =   9135
      _ExtentX        =   16113
      _ExtentY        =   7646
      _Version        =   393216
      HeadLines       =   1
      RowHeight       =   15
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
Attribute VB_Name = "frmAutoRptAllQueues"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim qRS         As ADODB.Recordset

Private Sub cmbQueue_Click()
    UpdateInputQ
End Sub
Private Sub cmdJobButton_Click(Index As Integer)
    Select Case Index
        Case 0
            UpdateInputQ
        Case 1
            SetJobStatus iqRS![jobSeq], iqRS![QStatus], 2
        Case 2
            SetJobStatus iqRS![jobSeq], iqRS![QStatus], 1
        Case 3
            AlterStartTime iqRS![jobSeq]
        Case 4
            AlterPriority iqRS![jobSeq]
        Case 5
            CancelJob iqRS![jobSeq]
    End Select
    UpdateInputQ
End Sub

Private Sub Form_Activate()
    If gDBIdx <> 0 And gDBIdx <> 3 Then
        MsgBox "You must be signed onto the LIVE database to run this option.", vbInformation, GetAppTitle
        Unload Me
    End If
End Sub

Private Sub Form_Load()
    LoadBatchQueues
    UpdateInputQ
End Sub
Private Sub Form_Resize()
    On Error Resume Next
    With Me.grdQ
        .height = Me.ScaleHeight - (Me.pBox1.height + Me.pBox1.Top + 150)
        .width = Me.ScaleWidth
        .Left = Me.ScaleLeft
    End With
    SetInputQWidths
End Sub
Private Sub dcIQueue_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
    Dim x   As String
    On Error Resume Next
    x = ""
    With Me.dcIQueue
        x = .Recordset.AbsolutePosition
        x = x & " of "
        x = x & iqCount
        .Caption = x
    End With
    With Me.dcIQueue.Recordset
        EnableButtons ""
        If iqCount > 0 Then
            If .AbsolutePosition = adPosBOF _
                Or .AbsolutePosition = adPosEOF _
                Or .AbsolutePosition = adPosUnknown Then
            Else
                EnableButtons UCase$(.fields("QStatus"))
            End If
        End If
    End With
End Sub
Private Sub SetJobStatus(jbID As Long, oldStat As String, newStat As Long)

    Dim rs              As ADODB.Recordset
    Dim rsOpen          As Boolean
    Dim rsSQL           As String
    
    Dim x               As String
    Dim t               As String
    Dim l               As Long
    Dim osp             As VB6MousePointer
    
    On Error GoTo SJS_ERR
    
    rsOpen = False
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    
    rsSQL = "select arsched_id,arsched_flag, " & _
        "dbo.fn_AR_DecodeSchedFlag(arsched_flag) as OldStat " & _
        "from auto_report_scheduler where arsched_id=" & jbID
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gJSDB, adOpenDynamic, adLockOptimistic
    rsOpen = True
    With rs
        If .EOF Then
            MsgBox "Error location JobID=" & jbID, vbCritical, GetAppTitle
            GoTo SJS_END
        End If
        If ![oldStat] <> oldStat Then
            MsgBox "Error changing status." & vbCrLf & vbCrLf & _
                "Status has altered since last screen refresh.", vbInformation, GetAppTitle
            GoTo SJS_END
        End If
        ![arsched_flag] = newStat
        .Update
        UpdateInputQ
    End With
    
SJS_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
SJS_ERR:
    Ehandler Err.Number, Err.Description
    GoTo SJS_END
End Sub
Private Sub UpdateInputQ()

    Dim cmd             As ADODB.Command
    Dim rs              As ADODB.Recordset
    Dim rsOpen          As Boolean
    Dim rsSQL           As String
    
    Dim x               As String
    Dim t               As String
    Dim qNm             As String
    
    Dim l               As Long
    Dim i               As Integer
    Dim osp             As VB6MousePointer
    
    On Error Resume Next
    rsOpen = False
    osp = GetMousePointer
    rsSQL = "usp_AR_ListAllQueuedJobs"
    iqCount = 0
    qNm = Me.cmbQueue
    
    On Error GoTo UIQ_ERR
    UpdateQStatCaption 0

    Set cmd = New ADODB.Command
    Set rs = New ADODB.Recordset
    Set iqRS = Nothing
    Set iqRS = New ADODB.Recordset
    Me.dcIQueue.Caption = ""
    
    With iqRS
        .fields.Append "JobSeq", adInteger, 4, adFldMayBeNull
        .fields.Append "QStatus", adVarChar, 20, adFldMayBeNull
        .fields.Append "Queue", adVarChar, 50, adFldMayBeNull
        .fields.Append "Priority", adInteger, 4, adFldMayBeNull
        .fields.Append "StartTime", adDate, 8, adFldMayBeNull
        .fields.Append "JobName", adVarChar, 250, adFldMayBeNull
        .fields.Append "Submitted", adDate, 8, adFldMayBeNull
        .fields.Append "MsgText", adVarChar, 255, adFldMayBeNull
        .Open
    End With
  
    SetMousePointer vb6Hourglass
    
    Set cmd = SetSQLStoredProc(rsSQL, gJSDB)
    Set rs = cmd.Execute
    rsOpen = True
    iqCount = 0
    
    With rs
        Do Until .EOF
            If qNm = "{All queues}" Or ![QueueName] = qNm Then
                iqRS.AddNew
                iqRS.fields("JobSeq") = ![arsched_id]
                iqRS.fields("QStatus") = ![QStatus]
                iqRS.fields("Queue") = ![QueueName]
                iqRS.fields("JobName") = ![arjob_desc]
                iqRS.fields("Submitted") = ![arsched_submitted]
                iqRS.fields("Priority") = ![arsched_priority]
                iqRS.fields("StartTime") = CDate(Format(![arsched_run_time], "yyyy-mm-dd") & " " & Format(![arsched_run_time], "hh:mm:ss AMPM"))
                l = DateDiff("s", iqRS.fields("StartTime"), Now())
                x = ""
                If ![arsched_flag] = 1 Then
                    x = x & " Waiting="
                Else
                    x = x & " Held For="
                End If
                x = x & SecsToHMSstring(l)
                iqRS![msgText] = x
                
                iqRS.Update
                iqCount = iqCount + 1
            End If
            .MoveNext
        Loop
    End With
    If iqCount > 0 Then
        With iqRS
            If Not (.BOF And .EOF) Then .MoveFirst
        End With
    Else
        iqRS.AddNew
        iqRS.fields("JobSeq") = 0
        iqRS.fields("JobName") = "{Empty queue}"
        iqRS.Update
        iqCount = 0
    End If
    
    Set Me.dcIQueue.Recordset = iqRS
    Me.dcIQueue.Recordset.MoveFirst
    Me.grdQ.Refresh
    SetInputQWidths
    
UIQ_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Set cmd = Nothing
    Exit Sub
UIQ_ERR:
    Ehandler Err.Number, Err.Description
    GoTo UIQ_END
End Sub
Private Sub SetInputQWidths()

    Dim i           As Integer
    Dim w           As Long
    Dim r           As Integer
    Dim c           As Integer
    Dim iDx         As Integer
    On Error Resume Next
    With Me.grdQ
        If .Columns.count = 8 Then
            .Columns(0).width = 740
            .Columns(1).width = 850
            .Columns(2).width = 1200
            .Columns(3).width = 750
            .Columns(4).width = 1450
            .Columns(5).width = 2950
            .Columns(6).width = 1950
            w = 0
            For i = 0 To 6
                w = w + .Columns(i).width
            Next i
            w = .width - (w + 450)
            If w < 300 Then w = 900
            .Columns(7).width = w
            c = .Columns.count
            r = iqCount
            .Columns(4).NumberFormat = gcGridTimeFmt
            .Columns(6).NumberFormat = gcGridTimeFmt
        End If
    End With
End Sub
Private Sub EnableButtons(jobStat As String)
    Dim i   As Integer
    'always leave refresh enabled
    For i = Me.cmdJobButton.LBound + 1 To Me.cmdJobButton.UBound
        Me.cmdJobButton(i).enabled = False
    Next i
    Select Case jobStat
        Case "PENDING"
            Me.cmdJobButton(1).enabled = True
            Me.cmdJobButton(3).enabled = True
            Me.cmdJobButton(4).enabled = True
            Me.cmdJobButton(5).enabled = True
        Case "HELD"
            Me.cmdJobButton(2).enabled = True
            Me.cmdJobButton(3).enabled = True
            Me.cmdJobButton(4).enabled = True
            Me.cmdJobButton(5).enabled = True
        Case "RUNNING"
            Me.cmdJobButton(5).enabled = True
    End Select
End Sub
Private Sub LoadBatchQueues()
    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    Dim osp         As VB6MousePointer
    Dim f           As ADODB.Field
    
    On Error GoTo LBQ_ERR
    rsOpen = False
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    rsSQL = "select * from auto_report_queues " & _
            "order by arq_desc"
    
    Set rs = New ADODB.Recordset
    Set qRS = New ADODB.Recordset
    rs.Open rsSQL, gJSDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    Me.cmbQueue.clear
    Me.cmbQueue.AddItem "{All queues}"
    With rs
        If Not .EOF Then
            For Each f In .fields
                qRS.fields.Append f.Name, f.Type, f.DefinedSize, adFldMayBeNull
            Next
            qRS.Open
            Do Until .EOF
                qRS.AddNew
                For Each f In .fields
                    qRS.fields(f.Name) = f.Value
                Next
                Me.cmbQueue.AddItem ![arq_desc]
                qRS.Update
                .MoveNext
            Loop
        End If
    End With
    
    Me.cmbQueue.ListIndex = 0
    
LBQ_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LBQ_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LBQ_END
End Sub

