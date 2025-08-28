VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form frmARSchedExecuteQ 
   Caption         =   "Execute Queue"
   ClientHeight    =   3390
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8610
   Icon            =   "frmARSchedExecuteQ.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   3390
   ScaleWidth      =   8610
   Begin VB.PictureBox pbox1 
      Align           =   1  'Align Top
      Height          =   855
      Left            =   0
      ScaleHeight     =   795
      ScaleWidth      =   8550
      TabIndex        =   1
      Top             =   0
      Width           =   8610
      Begin VB.CommandButton cmdJobButton 
         Height          =   375
         Index           =   4
         Left            =   4200
         Picture         =   "frmARSchedExecuteQ.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   8
         ToolTipText     =   "Change Priority"
         Top             =   120
         Width           =   375
      End
      Begin VB.CommandButton cmdJobButton 
         Height          =   375
         Index           =   3
         Left            =   3720
         Picture         =   "frmARSchedExecuteQ.frx":058C
         Style           =   1  'Graphical
         TabIndex        =   7
         ToolTipText     =   "Change start time"
         Top             =   120
         Width           =   375
      End
      Begin VB.CommandButton cmdJobButton 
         Height          =   375
         Index           =   5
         Left            =   4680
         Picture         =   "frmARSchedExecuteQ.frx":0716
         Style           =   1  'Graphical
         TabIndex        =   6
         ToolTipText     =   "Cancel Job"
         Top             =   120
         Width           =   375
      End
      Begin VB.TextBox txtFire 
         BackColor       =   &H0000FFFF&
         Height          =   285
         Left            =   2040
         TabIndex        =   5
         Top             =   120
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.CommandButton cmdJobButton 
         Height          =   375
         Index           =   0
         Left            =   2280
         Picture         =   "frmARSchedExecuteQ.frx":0B58
         Style           =   1  'Graphical
         TabIndex        =   4
         ToolTipText     =   "Refresh"
         Top             =   120
         Width           =   375
      End
      Begin VB.CommandButton cmdJobButton 
         Height          =   375
         Index           =   2
         Left            =   3240
         Picture         =   "frmARSchedExecuteQ.frx":0CA2
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Un-hold or release job"
         Top             =   120
         Width           =   375
      End
      Begin VB.CommandButton cmdJobButton 
         Height          =   375
         Index           =   1
         Left            =   2760
         Picture         =   "frmARSchedExecuteQ.frx":1124
         Style           =   1  'Graphical
         TabIndex        =   2
         ToolTipText     =   "Place job on hold"
         Top             =   120
         Width           =   375
      End
      Begin MSAdodcLib.Adodc dcXQueue 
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
         ForeColor       =   16384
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
         Caption         =   "dcXQueue"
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
         Height          =   615
         Left            =   5280
         TabIndex        =   9
         Top             =   120
         Width           =   2775
      End
   End
   Begin MSDataGridLib.DataGrid grdExecuteQueue 
      Align           =   1  'Align Top
      Bindings        =   "frmARSchedExecuteQ.frx":15A6
      Height          =   1695
      Left            =   0
      TabIndex        =   0
      Top             =   855
      Width           =   8610
      _ExtentX        =   15187
      _ExtentY        =   2990
      _Version        =   393216
      AllowUpdate     =   0   'False
      Appearance      =   0
      BorderStyle     =   0
      ForeColor       =   4210688
      HeadLines       =   1
      RowHeight       =   15
      RowDividerStyle =   0
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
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
Attribute VB_Name = "frmARSchedExecuteQ"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdJobButton_Click(Index As Integer)
    Select Case Index
        Case 0
            UpdateExecuteQ
        Case 1
            SetJobStatus xqRS![jobSeq], xqRS![QStatus], 2
        Case 1
            SetJobStatus xqRS![jobSeq], xqRS![QStatus], 1
        Case 3
            AlterStartTime xqRS![jobSeq]
        Case 4
            AlterPriority xqRS![jobSeq]
        Case 5
            CancelJob xqRS![jobSeq]
    End Select
    UpdateExecuteQ
End Sub

Private Sub Form_Activate()
    If gDBIdx <> 0 And gDBIdx <> 3 Then
        MsgBox "You must be signed onto the LIVE database to run this option.", vbInformation, GetAppTitle
        Unload Me
    End If
End Sub

Private Sub Form_Load()
    UpdateExecuteQ
End Sub
Private Sub Form_Resize()
    On Error Resume Next
    Me.grdExecuteQueue.height = Me.height - (Me.grdExecuteQueue.Top + 550)
    SetExecuteQWidths
End Sub
Private Sub dcxQueue_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
    Dim x   As String
    On Error Resume Next
    x = ""
    With Me.dcXQueue
        If xqCount = 0 Then xqCount = .Recordset.RecordCount
        x = .Recordset.AbsolutePosition
        x = x & " of "
        x = x & xqCount
        .Caption = x
    End With
    With Me.dcXQueue.Recordset
        EnableButtons ""
        If xqCount > 0 Then
            If .AbsolutePosition = adPosBOF _
                Or .AbsolutePosition = adPosEOF _
                Or .AbsolutePosition = adPosUnknown Then
            Else
                EnableButtons UCase$(.fields("QStatus"))
            End If
        End If
    End With
End Sub
Private Sub UpdateExecuteQ()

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
    rsSQL = "usp_AR_ListExecuteQueue"
    Me.cmdJobButton(0).SetFocus
    
    On Error GoTo UXQ_ERR
    UpdateQStatCaption 2
    
    EnableButtons -1
    
    Set cmd = New ADODB.Command
    Set rs = New ADODB.Recordset
    Me.dcXQueue.Caption = ""
    Set xqRS = Nothing
    Set xqRS = New ADODB.Recordset
'    Set Me.dcXQueue.Recordset = Nothing
    
    With xqRS
        .fields.Append "JobSeq", adInteger, 4, adFldMayBeNull
        .fields.Append "QStatus", adVarChar, 20, adFldMayBeNull
        .fields.Append "QName", adVarChar, 50, adFldMayBeNull
        .fields.Append "StartAt", adDate, 8, adFldMayBeNull
        .fields.Append "Priority", adInteger, 4, adFldMayBeNull
        .fields.Append "JobName", adVarChar, 250, adFldMayBeNull
        .fields.Append "Submitted", adDate, 8, adFldMayBeNull
        .fields.Append "Started", adDate, 8, adFldMayBeNull
        .fields.Append "MsgText", adVarChar, 255, adFldMayBeNull
        .Open
    End With
    
    SetMousePointer vb6Hourglass
    
    Set cmd = SetSQLStoredProc(rsSQL, gJSDB)
    Set rs = cmd.Execute
    rsOpen = True
    With rs
        If .EOF Then
            xqRS.AddNew
            xqRS.fields("JobSeq") = "0"
            xqRS.fields("JobName") = "{Empty queue}"
            xqRS.Update
        Else
            Do Until .EOF
                x = _
                    "JobSeq=" & ![arsched_id] & " " & ![QStatus] & _
                    " JobName=" & Trim$(![arjob_desc]) & _
                    " Submitted=" & Format(![arsched_submitted], "ddMMMyy hh:mm:ss")
                xqRS.AddNew
                xqRS.fields("JobSeq") = ![arsched_id]
                xqRS.fields("QStatus") = ![QStatus]
                xqRS.fields("QName") = ![QueueName]
                xqRS.fields("StartAt") = ![arsched_run_time]
                xqRS.fields("JobName") = ![arjob_desc]
                xqRS.fields("Submitted") = ![arsched_submitted]
                xqRS.fields("Started") = ![arsched_started]
                xqRS.fields("Priority") = ![arsched_priority]
                x = ""
                If ![arsched_flag] = 3 Then
                    x = x & " Started=" & Format(![arsched_started], "ddMMMyy hh:mm:ss")
                    l = DateDiff("s", ![arsched_started], Now())
                    x = x & " Elapsed=" & SecsToHMSstring(l)
                Else
                    l = DateDiff("s", ![arsched_submitted], Now())
                    x = x & " Delay=" & SecsToHMSstring(l)
                End If
                xqRS![msgText] = x
                xqRS.Update
                .MoveNext
            Loop
        End If
    End With
    
    With xqRS
        If Not (.BOF And .EOF) Then .MoveFirst
    End With
    Set Me.dcXQueue.Recordset = xqRS
    Me.dcXQueue.Recordset.MoveFirst
    Me.grdExecuteQueue.Refresh
    SetExecuteQWidths
    
UXQ_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Set cmd = Nothing
    Exit Sub
UXQ_ERR:
    Ehandler Err.Number, Err.Description
    GoTo UXQ_END
End Sub
Private Sub SetExecuteQWidths()
    Dim i           As Integer
    Dim w           As Long
    On Error Resume Next
    With Me.grdExecuteQueue
        If .Columns.count = 8 Then
            .Columns(0).width = 700
            .Columns(1).width = 700
            .Columns(2).width = 1450
            .Columns(3).width = 600
            .Columns(4).width = 2950
            .Columns(5).width = 1450
            .Columns(6).width = 1450
            w = 0
            For i = 0 To 6
                w = w + .Columns(i).width
            Next i
            w = .width - (w + 450)
            If w < 300 Then w = 900
            .Columns(7).width = w
            
            .Columns(2).NumberFormat = gcGridTimeFmt
            .Columns(5).NumberFormat = gcGridTimeFmt
            .Columns(6).NumberFormat = gcGridTimeFmt
            
        End If
    End With
End Sub
Private Sub Form_Unload(Cancel As Integer)
    If IsLoaded("mdiARScheduler") Then
        SetMenu 1
    End If
End Sub
Private Sub txtFire_Change()
    UpdateExecuteQ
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
        Case "SUBMITTED"
            Me.cmdJobButton(1).enabled = True
            Me.cmdJobButton(3).enabled = True
            Me.cmdJobButton(4).enabled = True
            Me.cmdJobButton(5).enabled = True
    End Select
End Sub
