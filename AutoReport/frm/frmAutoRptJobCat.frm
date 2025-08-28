VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form frmAutoRptJobCat 
   Caption         =   "Job Categories"
   ClientHeight    =   4215
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8145
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmAutoRptJobCat.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   4215
   ScaleWidth      =   8145
   Begin VB.PictureBox picButtons 
      Align           =   2  'Align Bottom
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   540
      Left            =   0
      ScaleHeight     =   540
      ScaleWidth      =   8145
      TabIndex        =   9
      Top             =   3345
      Width           =   8145
      Begin VB.CommandButton cmdSwitch 
         Height          =   375
         Left            =   4680
         Picture         =   "frmAutoRptJobCat.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   15
         ToolTipText     =   "Switch between single record and grid view"
         Top             =   90
         Width           =   375
      End
      Begin VB.CommandButton cmdClose 
         Caption         =   "&Close"
         Height          =   300
         Left            =   5880
         TabIndex        =   14
         Top             =   120
         Width           =   1095
      End
      Begin VB.CommandButton cmdRefresh 
         Caption         =   "&Refresh"
         Height          =   300
         Left            =   3521
         TabIndex        =   13
         Top             =   120
         Width           =   1095
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "&Delete"
         Height          =   300
         Left            =   2367
         TabIndex        =   12
         Top             =   120
         Width           =   1095
      End
      Begin VB.CommandButton cmdUpdate 
         Caption         =   "&Update"
         Height          =   300
         Left            =   1213
         TabIndex        =   11
         Top             =   120
         Width           =   1095
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "&Add"
         Height          =   300
         Left            =   59
         TabIndex        =   10
         Top             =   120
         Width           =   1095
      End
   End
   Begin VB.Frame frameFlds 
      BorderStyle     =   0  'None
      Height          =   3255
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   6735
      Begin VB.TextBox arq_id 
         BackColor       =   &H0000FFFF&
         DataField       =   "arq_id"
         DataSource      =   "datPrimaryRS"
         Height          =   285
         Left            =   3840
         TabIndex        =   19
         TabStop         =   0   'False
         Top             =   120
         Visible         =   0   'False
         Width           =   612
      End
      Begin VB.ComboBox cmbQueue 
         Height          =   315
         Left            =   2400
         TabIndex        =   2
         Top             =   840
         Width           =   3495
      End
      Begin VB.DirListBox Dir1 
         Height          =   765
         Left            =   360
         TabIndex        =   5
         Top             =   1920
         Width           =   5535
      End
      Begin VB.DriveListBox Drive1 
         Height          =   315
         Left            =   360
         TabIndex        =   4
         Top             =   1560
         Width           =   5535
      End
      Begin VB.TextBox txtFields 
         DataField       =   "arjobcat_def_save_folder"
         DataSource      =   "datPrimaryRS"
         Height          =   285
         Index           =   2
         Left            =   2400
         TabIndex        =   3
         Top             =   1200
         Width           =   3495
      End
      Begin VB.TextBox txtFields 
         DataField       =   "arjobcat_id"
         DataSource      =   "datPrimaryRS"
         Height          =   315
         Index           =   0
         Left            =   2400
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   120
         Width           =   975
      End
      Begin VB.TextBox txtFields 
         DataField       =   "arjobcat_desc"
         DataSource      =   "datPrimaryRS"
         Height          =   315
         Index           =   1
         Left            =   2400
         TabIndex        =   1
         Top             =   480
         Width           =   3495
      End
      Begin VB.Label Label1 
         Caption         =   "Default Batch Queue"
         Height          =   255
         Index           =   26
         Left            =   360
         TabIndex        =   18
         Top             =   840
         Width           =   1695
      End
      Begin VB.Label lblLabels 
         Caption         =   "Output Save Folder"
         Height          =   255
         Index           =   2
         Left            =   360
         TabIndex        =   17
         Top             =   1200
         Width           =   1575
      End
      Begin VB.Label lblLabels 
         Caption         =   "Category ID"
         Height          =   255
         Index           =   0
         Left            =   360
         TabIndex        =   8
         Top             =   120
         Width           =   1095
      End
      Begin VB.Label lblLabels 
         Caption         =   "Description"
         Height          =   255
         Index           =   1
         Left            =   360
         TabIndex        =   7
         Top             =   480
         Width           =   1815
      End
   End
   Begin MSAdodcLib.Adodc datPrimaryRS 
      Align           =   2  'Align Bottom
      Height          =   330
      Left            =   0
      Top             =   3885
      Width           =   8145
      _ExtentX        =   14367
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
      Caption         =   " "
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSDataGridLib.DataGrid grdDB 
      Align           =   1  'Align Top
      Bindings        =   "frmAutoRptJobCat.frx":058C
      Height          =   1965
      Left            =   0
      TabIndex        =   16
      Top             =   0
      Width           =   8145
      _ExtentX        =   14367
      _ExtentY        =   3466
      _Version        =   393216
      AllowUpdate     =   -1  'True
      ForeColor       =   0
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
Attribute VB_Name = "frmAutoRptJobCat"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Dim formDMode           As Long
Dim qRS                 As ADODB.Recordset

Private Sub cmdSwitch_Click()
    SetFormDMode
End Sub
Private Sub Dir1_Change()
    Me.txtFields(2) = Me.Dir1.Path
End Sub
Private Sub Drive1_Change()
    Me.Dir1.Path = Me.Drive1.Drive
End Sub
Private Sub arq_ID_Change()
    SetQueue
End Sub
Private Sub cmbQueue_Click()
    SetCmbQueue
End Sub

Private Sub Form_Activate()
    If gDBIdx <> 0 And gDBIdx <> 3 Then
        MsgBox "You must be signed onto the LIVE database to run this option.", vbInformation, GetAppTitle
        Unload Me
    End If
End Sub

Private Sub Form_Load()
    Dim rsSQL       As String
    
    Me.width = GSTDDeFrmWidth
    Me.height = GSTDDeFrmHeight
    LoadQueues
    
    rsSQL = "SELECT * FROM auto_report_job_cat"

    formDMode = 2
    SetFormDMode
    With Me.datPrimaryRS
        .ConnectionString = gJSDB.ConnectionString
        .RecordSource = rsSQL
        .Refresh
    End With
End Sub
Private Sub Form_Resize()
    If Me.width < GSTDDeFrmWidth Then Me.width = GSTDDeFrmWidth
    If Me.height < 4620 Then Me.height = 4620
    Me.grdDB.height = Me.ScaleHeight _
                    - Me.datPrimaryRS.height _
                    - 30 _
                    - Me.picButtons.height
    Me.frameFlds.height = Me.grdDB.height
    Me.Dir1.height = Me.frameFlds.height - (Me.Dir1.Top + 50)
End Sub
Private Sub Form_Unload(Cancel As Integer)
    SetMousePointer vb6Default
End Sub
Private Sub datPrimaryRS_Error(ByVal ErrorNumber As Long, Description As String, ByVal Scode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, fCancelDisplay As Boolean)
    Ehandler Err.Number, Err.Description, _
        " Data Error (" & ErrorNumber & ") " & Description
End Sub
Private Sub datPrimaryRS_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
    Dim x       As String
    On Error Resume Next
    With Me.datPrimaryRS
        x = "Record: " & CStr(.Recordset.AbsolutePosition)
        If .Recordset.RecordCount > -1 Then
            x = x & " of " & .Recordset.RecordCount
        End If
        .Caption = x
        Me.Dir1.Path = .Recordset![arjobcat_def_save_folder]
    End With
End Sub
Private Sub datPrimaryRS_WillChangeRecord(ByVal adReason As ADODB.EventReasonEnum, ByVal cRecords As Long, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
    Dim bCancel As Boolean
    Select Case adReason
        Case adRsnAddNew
        Case adRsnClose
        Case adRsnDelete
        Case adRsnFirstChange
        Case adRsnMove
        Case adRsnRequery
        Case adRsnResynch
        Case adRsnUndoAddNew
        Case adRsnUndoDelete
        Case adRsnUndoUpdate
        Case adRsnUpdate
    End Select
    If bCancel Then adStatus = adStatusCancel
End Sub
Private Sub cmdAdd_Click()
    On Error GoTo AddErr
    If formDMode = 1 Then
        Me.datPrimaryRS.Recordset.AddNew
    Else
        Me.datPrimaryRS.Recordset.MoveLast
        Me.grdDB.SetFocus
        SendKeys "{down}"
    End If
    Exit Sub
AddErr:
    Ehandler Err.Number, Err.Description
End Sub
Private Sub cmdDelete_Click()
    On Error GoTo DeleteErr
    With Me.datPrimaryRS.Recordset
        .Delete
        .MoveNext
        If .EOF Then .MoveLast
    End With
    Exit Sub
DeleteErr:
    Ehandler Err.Number, Err.Description
End Sub
Private Sub cmdRefresh_Click()
    On Error GoTo RefreshErr
    Me.datPrimaryRS.Refresh
    Exit Sub
RefreshErr:
    Ehandler Err.Number, Err.Description
End Sub
Private Sub cmdUpdate_Click()
    On Error GoTo UpdateErr
    Me.datPrimaryRS.Recordset.UpdateBatch adAffectAll
    Exit Sub
UpdateErr:
    Ehandler Err.Number, Err.Description
End Sub
Private Sub cmdClose_Click()
    Unload Me
End Sub
Private Sub SetFormDMode()
    Dim i       As Integer
    For i = Me.txtFields.LBound To Me.txtFields.UBound
        Me.txtFields(i).Visible = False
        Me.lblLabels(i).Visible = False
    Next i
    Me.grdDB.Visible = False
    Me.frameFlds.Visible = False
    If formDMode = 2 Then
        For i = Me.txtFields.LBound To Me.txtFields.UBound
            Me.txtFields(i).Visible = True
            Me.lblLabels(i).Visible = True
        Next i
        Me.frameFlds.Visible = True
        formDMode = 1
    Else
        Me.grdDB.Visible = True
        formDMode = 2
    End If
End Sub
Private Sub SetQueue()
    Dim b       As Boolean
    On Error Resume Next
    b = False
    With qRS
        .MoveFirst
        Do Until .EOF Or b
            If Me.arq_id = ![arq_id] Then
                b = True
                Me.cmbQueue = ![arq_desc]
            Else
                .MoveNext
            End If
        Loop
    End With
    If Not b Then Me.cmbQueue = ""
End Sub
Private Sub SetCmbQueue()
    Dim b       As Boolean
    On Error Resume Next
    b = False

    With qRS
        .MoveFirst
        Do Until .EOF Or b
            If Me.cmbQueue = ![arq_desc] Then
                b = True
                Me.arq_id = ![arq_id]
            Else
                .MoveNext
            End If
        Loop
    End With
End Sub
Private Sub LoadQueues()
    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    Dim osp         As VB6MousePointer
    Dim f           As ADODB.Field
    
    On Error GoTo LAM_ERR
    rsOpen = False
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    Me.cmbQueue.clear
    rsSQL = "select * from auto_report_queues order by arq_desc"
    
    Set rs = New ADODB.Recordset
    Set qRS = New ADODB.Recordset
    rs.Open rsSQL, gJSDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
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
    
LAM_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LAM_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LAM_END
End Sub
