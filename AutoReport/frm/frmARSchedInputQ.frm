VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form frmARSchedInputQ 
   Caption         =   "Input Queue"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8130
   Icon            =   "frmARSchedInputQ.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   3195
   ScaleWidth      =   8130
   Begin VB.PictureBox pbox1 
      Align           =   1  'Align Top
      Height          =   735
      Left            =   0
      ScaleHeight     =   675
      ScaleWidth      =   8070
      TabIndex        =   1
      Top             =   0
      Width           =   8130
      Begin VB.CommandButton cmdJobButton 
         Height          =   375
         Index           =   4
         Left            =   4200
         Picture         =   "frmARSchedInputQ.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   8
         ToolTipText     =   "Change Priority"
         Top             =   120
         Width           =   375
      End
      Begin VB.CommandButton cmdJobButton 
         Height          =   375
         Index           =   1
         Left            =   2760
         Picture         =   "frmARSchedInputQ.frx":058C
         Style           =   1  'Graphical
         TabIndex        =   7
         ToolTipText     =   "Place job on hold"
         Top             =   120
         Width           =   375
      End
      Begin VB.CommandButton cmdJobButton 
         Height          =   375
         Index           =   2
         Left            =   3240
         Picture         =   "frmARSchedInputQ.frx":0A0E
         Style           =   1  'Graphical
         TabIndex        =   6
         ToolTipText     =   "Un-hold or release job"
         Top             =   120
         Width           =   375
      End
      Begin VB.CommandButton cmdJobButton 
         Height          =   375
         Index           =   0
         Left            =   2280
         Picture         =   "frmARSchedInputQ.frx":0E90
         Style           =   1  'Graphical
         TabIndex        =   5
         ToolTipText     =   "Refresh"
         Top             =   120
         Width           =   375
      End
      Begin VB.CommandButton cmdJobButton 
         Height          =   375
         Index           =   5
         Left            =   4680
         Picture         =   "frmARSchedInputQ.frx":0FDA
         Style           =   1  'Graphical
         TabIndex        =   4
         ToolTipText     =   "Cancel Job"
         Top             =   120
         Width           =   375
      End
      Begin VB.CommandButton cmdJobButton 
         Height          =   375
         Index           =   3
         Left            =   3720
         Picture         =   "frmARSchedInputQ.frx":141C
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Change start time"
         Top             =   120
         Width           =   375
      End
      Begin VB.TextBox txtFire 
         BackColor       =   &H0000FFFF&
         Height          =   285
         Left            =   3720
         TabIndex        =   2
         Top             =   240
         Visible         =   0   'False
         Width           =   255
      End
      Begin MSAdodcLib.Adodc dcIQueue 
         Height          =   375
         Left            =   120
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
         Left            =   5280
         TabIndex        =   9
         Top             =   120
         Width           =   2775
      End
   End
   Begin MSDataGridLib.DataGrid grdInputQueue 
      Align           =   1  'Align Top
      Bindings        =   "frmARSchedInputQ.frx":15A6
      Height          =   1695
      Left            =   0
      TabIndex        =   0
      Top             =   735
      Width           =   8130
      _ExtentX        =   14340
      _ExtentY        =   2990
      _Version        =   393216
      AllowUpdate     =   0   'False
      Appearance      =   0
      BorderStyle     =   0
      ForeColor       =   4194304
      HeadLines       =   1
      RowHeight       =   15
      RowDividerStyle =   0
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
End
Attribute VB_Name = "frmARSchedInputQ"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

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
    UpdateInputQ
End Sub
Private Sub Form_Resize()
    On Error Resume Next
    Me.grdInputQueue.height = Me.height - (Me.grdInputQueue.Top + 550)
    SetInputQWidths
End Sub
Private Sub Form_Unload(Cancel As Integer)
    If IsLoaded("mdiARScheduler") Then
        SetMenu 0
    End If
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
    Dim l               As Long
    Dim i               As Integer
    Dim osp             As VB6MousePointer
    
    On Error Resume Next
    rsOpen = False
    osp = GetMousePointer
    rsSQL = "usp_AR_ListQueuedJobs"
    iqCount = 0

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
    With rs
        If .EOF Then
            iqRS.AddNew
            iqRS.fields("JobSeq") = 0
            iqRS.fields("JobName") = "{Empty queue}"
            iqRS.Update
            iqCount = 0
        Else
            Do Until .EOF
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
                .MoveNext
            Loop
        End If
    End With
    
    With iqRS
        If Not (.BOF And .EOF) Then .MoveFirst
    End With

    Set Me.dcIQueue.Recordset = iqRS
    Me.dcIQueue.Recordset.MoveFirst
    Me.grdInputQueue.Refresh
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
    With Me.grdInputQueue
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
Private Sub txtFire_Change()
    UpdateInputQ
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

