VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Begin VB.Form frmARSchedExeStreams 
   Caption         =   "Execution Streams"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8670
   Icon            =   "frmARSchedExeStreams.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   3195
   ScaleWidth      =   8670
   Begin VB.PictureBox pbox1 
      Align           =   1  'Align Top
      Height          =   855
      Left            =   0
      ScaleHeight     =   795
      ScaleWidth      =   8610
      TabIndex        =   1
      Top             =   0
      Width           =   8670
      Begin VB.CommandButton cmdJobCancel 
         Height          =   375
         Left            =   3000
         Picture         =   "frmARSchedExeStreams.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   0
         ToolTipText     =   "Cancel Job"
         Top             =   120
         Width           =   375
      End
      Begin VB.CommandButton Command1 
         Caption         =   "Command1"
         Height          =   255
         Left            =   7080
         TabIndex        =   9
         Top             =   240
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox txtStreams 
         Height          =   285
         Left            =   4080
         Locked          =   -1  'True
         TabIndex        =   6
         Top             =   360
         Width           =   855
      End
      Begin VB.CommandButton cmdSetStreams 
         Caption         =   "Set"
         Height          =   255
         Left            =   5760
         TabIndex        =   5
         Top             =   360
         Width           =   735
      End
      Begin VB.CommandButton cmdRefresh 
         Height          =   375
         Left            =   2520
         Picture         =   "frmARSchedExeStreams.frx":0884
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Refresh"
         Top             =   120
         Width           =   375
      End
      Begin VB.TextBox txtFire 
         BackColor       =   &H0000FFFF&
         Height          =   285
         Left            =   2280
         TabIndex        =   2
         Top             =   240
         Visible         =   0   'False
         Width           =   255
      End
      Begin MSAdodcLib.Adodc dcExe 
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
      Begin VB.Label Label2 
         Caption         =   "Execution Streams (0 to 255)"
         Height          =   255
         Left            =   4080
         TabIndex        =   8
         Top             =   120
         Width           =   2295
      End
      Begin MSForms.SpinButton spinStreams 
         Height          =   255
         Left            =   5040
         TabIndex        =   7
         Top             =   360
         Width           =   615
         Size            =   "1085;450"
         Max             =   255
      End
   End
   Begin MSDataGridLib.DataGrid grdExe 
      Align           =   1  'Align Top
      Bindings        =   "frmARSchedExeStreams.frx":09CE
      Height          =   1215
      Left            =   0
      TabIndex        =   4
      Top             =   855
      Width           =   8670
      _ExtentX        =   15293
      _ExtentY        =   2143
      _Version        =   393216
      AllowUpdate     =   0   'False
      Appearance      =   0
      BorderStyle     =   0
      ForeColor       =   0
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
Attribute VB_Name = "frmARSchedExeStreams"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim WithEvents sRS             As ADODB.Recordset
Attribute sRS.VB_VarHelpID = -1

Private Sub cmdJobCancel_Click()
    Dim mResp           As Integer
    Dim sts             As Long
    mResp = MsgBox("Abort job?", vbCritical + vbYesNo + vbDefaultButton2, App.Title)
    If mResp = vbYes Then
        KillSon Me.dcExe.Recordset.AbsolutePosition - 1
    End If
End Sub
Private Sub cmdRefresh_Click()
    UpdateStreams
End Sub
Private Sub Command1_Click()
    Dim b   As Boolean
    b = CreateSon("calc.exe", "", 1, 2, "TEST CALC")
End Sub
Private Sub dcExe_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
    On Error Resume Next
    With Me.dcExe
        .Caption = .Recordset.AbsolutePosition & " of " & .Recordset.RecordCount
    End With
End Sub
Private Sub Form_Load()
    Me.txtStreams = gExeStreams
    Me.spinStreams.Value = gExeStreams
    UpdateStreams
End Sub
Private Sub Form_Resize()
    On Error Resume Next
    Me.grdExe.Height = Me.Height - (Me.grdExe.Top + 550)
    SetExeQWidths
End Sub
Private Sub spinStreams_Change()
    Me.txtStreams = Me.spinStreams.Value
End Sub
Private Sub cmdSetStreams_Click()
    Dim s       As Long
    Dim i       As Long
    Dim c       As Long
    s = Me.txtStreams
    If gCPC_maxSons < s Then
        gCPC_maxSons = s
    Else
        If gCP_numSons < s Then
            gCPC_maxSons = s
        Else
            MsgBox gCP_numSons & _
                " streams already being processed.", _
                vbInformation, App.Title
        End If
    End If
    gExeStreams = gCPC_maxSons
    
End Sub
Private Sub UpdateStreams()
    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim i           As Long
    Dim t           As Long
    
    On Error Resume Next
    
    Set sRS = Nothing
    Set rs = New ADODB.Recordset
    Me.cmdRefresh.SetFocus
    With rs
        .Fields.Append "Stream", adInteger, 4, adFldMayBeNull
        .Fields.Append "JobSeq", adInteger, 4, adFldMayBeNull
        .Fields.Append "Started", adDate, 8, adFldMayBeNull
        .Fields.Append "Elapsed", adVarChar, 20, adFldMayBeNull
        .Fields.Append "JobID", adInteger, 4, adFldMayBeNull
        .Fields.Append "JobName", adVarChar, 50, adFldMayBeNull
        .Fields.Append "Process", adInteger, 4, adFldMayBeNull
        .Fields.Append "Thread", adInteger, 4, adFldMayBeNull
        .Fields.Append "ProcessID", adInteger, 4, adFldMayBeNull
        .Fields.Append "ThreadID", adInteger, 4, adFldMayBeNull
        rs.Open
    End With
    With rs
        For i = 0 To gCP_numSons - 1
            If IsProcessRunning(gCP_lhProcess(i)) And gCP_lhProcess(i) > 0 Then
                .AddNew
                ![Stream] = i
                ![jobSeq] = gCP_lJobSeq(i)
                ![Started] = gCP_dStarted(i)
                ![jobID] = gCP_lJobID(i)
                t = Time2Secs(Now()) - Time2Secs(gCP_dStarted(i))
                ![Elapsed] = SecsToHMSstring(t)
                ![jobName] = gCP_strJobName(i)
                ![Process] = gCP_lhProcess(i)
                ![Thread] = gCP_lhThread(i)
                ![ProcessID] = gCP_ldwProcessID(i)
                ![ThreadID] = gCP_ldwThreadID(i)
                .Update
            End If
        Next i
    End With
    
    For i = 0 To gCP_numSons - 1
        If Not IsProcessRunning(gCP_lhProcess(i)) Then
            KillSon i
        End If
    Next i
    
    Set Me.dcExe.Recordset = rs
    If Not (rs.EOF And rs.BOF) Then Me.dcExe.Recordset.MoveFirst
    SetExeQWidths
    
End Sub
Private Sub SetExeQWidths()
    Dim i           As Integer
    Dim w           As Long
    On Error Resume Next
    With Me.grdExe
        If .Columns.Count = 10 Then
            .Columns(0).Width = 800
            .Columns(1).Width = 800
            .Columns(2).Width = 1450
            .Columns(2).NumberFormat = "ddmmmyy hh:mm:ss"
            .Columns(3).Width = 1200
            .Columns(4).Width = 800
            
            .Columns(6).Width = 800
            .Columns(7).Width = 800
            .Columns(8).Width = 800
            .Columns(9).Width = 800
            
            w = 0
            For i = 0 To 4
                w = w + .Columns(i).Width
            Next i
            For i = 6 To 9
                w = w + .Columns(i).Width
            Next i
            w = .Width - (w + 450)
            If w < 2000 Then w = 2000
            .Columns(5).Width = w
        End If
    End With
End Sub
Private Sub txtFire_Change()
    UpdateStreams
End Sub
