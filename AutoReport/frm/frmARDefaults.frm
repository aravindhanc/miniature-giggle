VERSION 5.00
Begin VB.Form frmARDefaults 
   Caption         =   "Default Settings"
   ClientHeight    =   3480
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9360
   Icon            =   "frmARDefaults.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   3480
   ScaleWidth      =   9360
   Begin VB.Frame frameTabs 
      Height          =   3375
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9255
      Begin VB.ListBox lstSettDef 
         ForeColor       =   &H00004000&
         Height          =   2400
         Left            =   6720
         TabIndex        =   17
         Top             =   600
         Width           =   2415
      End
      Begin VB.TextBox txtDefStreams 
         Height          =   285
         Left            =   5400
         TabIndex        =   16
         Top             =   2760
         Width           =   855
      End
      Begin VB.TextBox txtDefCyc 
         Height          =   285
         Index           =   3
         Left            =   4200
         TabIndex        =   15
         Top             =   2760
         Width           =   855
      End
      Begin VB.TextBox txtDefCyc 
         Height          =   285
         Index           =   2
         Left            =   3240
         TabIndex        =   14
         Top             =   2760
         Width           =   855
      End
      Begin VB.TextBox txtDefCyc 
         Height          =   285
         Index           =   1
         Left            =   2280
         TabIndex        =   13
         Top             =   2760
         Width           =   855
      End
      Begin VB.TextBox txtDefCyc 
         Height          =   285
         Index           =   0
         Left            =   1320
         TabIndex        =   12
         Top             =   2760
         Width           =   855
      End
      Begin VB.TextBox txtDefCPwd 
         Height          =   285
         IMEMode         =   3  'DISABLE
         Left            =   4320
         PasswordChar    =   "*"
         TabIndex        =   11
         Top             =   1080
         Width           =   1935
      End
      Begin VB.TextBox txtDefCUser 
         Height          =   285
         Left            =   2400
         TabIndex        =   10
         Top             =   1080
         Width           =   1935
      End
      Begin VB.ComboBox cmbDefDB 
         Height          =   315
         Left            =   120
         TabIndex        =   9
         Top             =   1080
         Width           =   2295
      End
      Begin VB.TextBox txtDefRptPath 
         Height          =   285
         Left            =   1200
         TabIndex        =   8
         Top             =   1440
         Width           =   5055
      End
      Begin VB.TextBox txtDefDesc 
         Height          =   285
         Left            =   1200
         TabIndex        =   7
         Top             =   480
         Width           =   5055
      End
      Begin VB.TextBox txtDefID 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400000&
         Height          =   285
         Left            =   120
         Locked          =   -1  'True
         TabIndex        =   6
         Top             =   480
         Width           =   855
      End
      Begin VB.CommandButton cmdDefSave 
         Caption         =   "Save"
         Height          =   315
         Left            =   6720
         TabIndex        =   5
         Top             =   165
         Width           =   735
      End
      Begin VB.CommandButton cmdDefAdd 
         Caption         =   "Add"
         Height          =   315
         Left            =   8400
         TabIndex        =   4
         Top             =   165
         Width           =   735
      End
      Begin VB.TextBox txtDefSMTPPort 
         Height          =   285
         Left            =   2160
         TabIndex        =   3
         Top             =   2160
         Width           =   855
      End
      Begin VB.TextBox txtDefSMTPServer 
         Height          =   285
         Left            =   4440
         TabIndex        =   2
         Top             =   2160
         Width           =   1815
      End
      Begin VB.TextBox txtDefSMTPFrom 
         Height          =   285
         Left            =   1200
         TabIndex        =   1
         Top             =   1800
         Width           =   5055
      End
      Begin VB.Label Label1 
         Caption         =   "Housekeeping"
         Height          =   255
         Index           =   18
         Left            =   4200
         TabIndex        =   33
         Top             =   2520
         Width           =   1095
      End
      Begin VB.Label Label1 
         Caption         =   "Execute"
         Height          =   255
         Index           =   17
         Left            =   3240
         TabIndex        =   32
         Top             =   2520
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Submitter"
         Height          =   255
         Index           =   16
         Left            =   2280
         TabIndex        =   31
         Top             =   2520
         Width           =   855
      End
      Begin VB.Label Label1 
         Caption         =   "Interactive"
         Height          =   255
         Index           =   15
         Left            =   1320
         TabIndex        =   30
         Top             =   2520
         Width           =   855
      End
      Begin VB.Label Label1 
         Caption         =   "Cycle Times"
         Height          =   255
         Index           =   14
         Left            =   120
         TabIndex        =   29
         Top             =   2760
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Password"
         Height          =   255
         Index           =   13
         Left            =   4320
         TabIndex        =   28
         Top             =   840
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Crystal User Name"
         Height          =   255
         Index           =   12
         Left            =   2400
         TabIndex        =   27
         Top             =   840
         Width           =   1455
      End
      Begin VB.Label Label1 
         Caption         =   "Crystal Reports Database"
         Height          =   255
         Index           =   11
         Left            =   120
         TabIndex        =   26
         Top             =   840
         Width           =   2055
      End
      Begin VB.Label Label1 
         Caption         =   "Report Path"
         Height          =   255
         Index           =   9
         Left            =   120
         TabIndex        =   25
         Top             =   1440
         Width           =   975
      End
      Begin VB.Label Label7 
         Caption         =   "Description"
         Height          =   255
         Index           =   1
         Left            =   1200
         TabIndex        =   24
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label Label7 
         Caption         =   "ID"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   23
         Top             =   240
         Width           =   615
      End
      Begin VB.Label Label1 
         Caption         =   "Streams"
         Height          =   255
         Index           =   19
         Left            =   5400
         TabIndex        =   22
         Top             =   2520
         Width           =   855
      End
      Begin VB.Label Label6 
         Caption         =   "Scheduler"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   21
         Top             =   2400
         Width           =   1095
      End
      Begin VB.Label Label1 
         Caption         =   "SMTP Port"
         Height          =   255
         Index           =   6
         Left            =   1200
         TabIndex        =   20
         Top             =   2160
         Width           =   855
      End
      Begin VB.Label Label1 
         Caption         =   "SMTP Server"
         Height          =   255
         Index           =   10
         Left            =   3240
         TabIndex        =   19
         Top             =   2160
         Width           =   1095
      End
      Begin VB.Label Label1 
         Caption         =   "E-mail From"
         Height          =   255
         Index           =   20
         Left            =   120
         TabIndex        =   18
         Top             =   1800
         Width           =   975
      End
   End
End
Attribute VB_Name = "frmARDefaults"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare Function SQLDataSources Lib "ODBC32.DLL" (ByVal henv&, ByVal fDirection%, ByVal szDSN$, ByVal cbDSNMax%, pcbDSN%, ByVal szDescription$, ByVal cbDescriptionMax%, pcbDescription%) As Integer
Private Declare Function SQLAllocEnv% Lib "ODBC32.DLL" (env&)
Const SQL_SUCCESS As Long = 0
Const SQL_FETCH_NEXT As Long = 1
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub Form_Activate()
    If gDBIdx <> 0 And gDBIdx <> 3 Then
        MsgBox "You must be signed onto the LIVE database to run this option.", vbInformation, GetAppTitle
        Unload Me
    End If
End Sub

Private Sub Form_Load()
    GetDSNsAndDrivers
    LoadDefSettings
    
    Call InitForm(Me)
    
End Sub
Private Sub cmdDefAdd_Click()
    ClearDefFields
    Me.txtDefDesc.SetFocus
End Sub
Private Sub cmdDefSave_Click()
    SaveDefSettings
    LoadDefSettings
End Sub
Private Sub Form_Resize()
    On Error Resume Next
    
    Call ResizeMe(Me)
    
'    If Me.height < 3885 Then Me.height = 3885
'    If Me.width < 9480 Then Me.width = 9480
End Sub

Private Sub lstSettDef_Click()
    
    Dim i       As Long
    Dim x       As String
    Dim dfID    As Long
    
    x = NullToS(Me.lstSettDef)
    i = InStr(x, "-")
    If i > 0 Then
        dfID = CLng(Left$(x, i - 1))
        If dfID > 0 Then ShowDefRecord dfID
    End If
End Sub
Private Sub GetDSNsAndDrivers()

    Dim i As Integer
    Dim sDSNItem As String * 1024
    Dim sDRVItem As String * 1024
    Dim sDSN As String
    Dim sDRV As String
    Dim iDSNLen As Integer
    Dim iDRVLen As Integer
    Dim lHenv As Long         'handle to the environment

    On Error Resume Next
    'get the DSNs
    If SQLAllocEnv(lHenv) <> -1 Then
        Do Until i <> SQL_SUCCESS
            sDSNItem = Space$(1024)
            sDRVItem = Space$(1024)
            i = SQLDataSources(lHenv, SQL_FETCH_NEXT, _
                    sDSNItem, 1024, iDSNLen, _
                    sDRVItem, 1024, iDRVLen)
            sDSN = Left$(sDSNItem, iDSNLen)
            sDRV = Left$(sDRVItem, iDRVLen)
                
            If sDSN <> Space(iDSNLen) Then
                Me.cmbDefDB.AddItem sDSN
            End If
        Loop
    End If
    
    If Me.cmbDefDB.ListCount > 0 Then Me.cmbDefDB.ListIndex = 0
    
End Sub
Private Sub ShowDefRecord(rID As Long)

    Dim rs              As ADODB.Recordset
    Dim rsOpen          As Boolean
    Dim rsSQL           As String
    Dim x               As String
    Dim osp             As VB6MousePointer
    
    On Error GoTo SDR_ERR
    rsOpen = False
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    ClearDefFields
    
    rsSQL = "select *" & _
            "from auto_report_defaults " & _
            "where ardef_id=" & rID
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gJSDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs
        If .EOF Then
            MsgBox "Cannot locate default# " & rID, vbCritical, GetAppTitle
            GoTo SDR_END
        End If
        Me.txtDefID = rID
        Me.txtDefDesc = NullToS(![ardef_desc])
        Me.cmbDefDB = NullToS(![ardef_report_datasource])
        Me.txtDefRptPath = NullToS(![ardef_report_path])
        Me.txtDefCPwd = NullToS(![ardef_crystal_pwd])
        Me.txtDefCUser = NullToS(![ardef_crystal_userid])
        Me.txtDefCyc(0) = intNullToZero(![ardef_interactive_cycle])
        Me.txtDefCyc(1) = intNullToZero(![ardef_submit_cycle])
        Me.txtDefCyc(2) = intNullToZero(![ardef_execute_cycle])
        Me.txtDefCyc(3) = intNullToZero(![ardef_housekeeping_cycle])
        Me.txtDefStreams = intNullToZero(![ardef_execution_streams])
        Me.txtDefSMTPFrom = NullToS(![ardef_smtp_from])
        Me.txtDefSMTPPort = NullToS(![ardef_smtp_port])
        Me.txtDefSMTPServer = NullToS(![ardef_smtp_server])
        
    End With
SDR_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
SDR_ERR:
    Ehandler Err.Number, Err.Description
    GoTo SDR_END
End Sub
Private Sub ClearDefFields()
    Me.txtDefDesc = ""
    Me.txtDefID = ""
    Me.cmbDefDB.ListIndex = 0
    Me.txtDefCPwd = ""
    Me.txtDefCUser = ""
    Me.txtDefCyc(0) = 30
    Me.txtDefCyc(1) = 20
    Me.txtDefCyc(2) = 10
    Me.txtDefCyc(3) = 60
    Me.txtDefRptPath = ""
    Me.txtDefStreams = 4
    Me.txtDefSMTPFrom = ""
    Me.txtDefSMTPPort = ""
    Me.txtDefSMTPServer = ""
End Sub
Private Sub LoadDefSettings()
    
    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    Dim osp         As VB6MousePointer
    Dim f           As ADODB.Field
    
    On Error GoTo LDS_ERR
    rsOpen = False
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    
    rsSQL = "select  rtrim(ltrim(rtrim(convert(char(5),ardef_id)) + " & _
                "'-' + ardef_desc)) " & _
        "as DefDesc " & _
        "from auto_report_defaults as ard " & _
        "order By ardef_desc"
    Me.lstSettDef.clear
    
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gJSDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True

    With rs
        Do Until .EOF
            Me.lstSettDef.AddItem ![DefDesc]
            .MoveNext
        Loop
    End With
    
LDS_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LDS_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LDS_END
End Sub
Private Sub SaveDefSettings()
    
    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    
    Dim defID       As Long
    Dim i           As Long
    Dim c           As Long
    Dim osp         As VB6MousePointer

    On Error GoTo SDS_ERR
    
    rsOpen = False
    osp = GetMousePointer
    
    If CalcLen(Me.txtDefDesc) < 1 Then
        MsgBox "Description is required", vbInformation, GetAppTitle
        Me.txtDefDesc.SetFocus
        GoTo SDS_END
    End If
    For i = Me.txtDefCyc.LBound To Me.txtDefCyc.UBound
        c = intNullToZero(Me.txtDefCyc(i))
        If c < 1 Or c > 60 Then
            MsgBox "Cycle time must be 1 to 60", vbInformation, GetAppTitle
            Me.txtDefCyc(i).SetFocus
            GoTo SDS_END
        End If
    Next i
    
    SetMousePointer vb6Hourglass
    defID = intNullToZero(Me.txtDefID)
    If defID = 0 Then defID = -1
    rsSQL = "select * from auto_report_defaults " & _
        "where ardef_id=" & defID
    
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gJSDB, adOpenDynamic, adLockOptimistic
    rsOpen = True
    
    With rs
        If defID < 0 Then
            .AddNew
        Else
            If .EOF Then
                MsgBox "Error locating ID=" & defID, vbCritical, GetAppTitle
                GoTo SDS_END
            End If
        End If
        
        ![ardef_crystal_pwd] = NullToS(Me.txtDefCPwd)
        ![ardef_crystal_userid] = NullToS(Me.txtDefCUser)
        ![ardef_interactive_cycle] = intNullToZero(Me.txtDefCyc(0))
        ![ardef_submit_cycle] = intNullToZero(Me.txtDefCyc(1))
        ![ardef_execute_cycle] = intNullToZero(Me.txtDefCyc(2))
        ![ardef_housekeeping_cycle] = intNullToZero(Me.txtDefCyc(3))
        ![ardef_execution_streams] = intNullToZero(Me.txtDefStreams)
        ![ardef_desc] = NullToS(Me.txtDefDesc)
        ![ardef_report_path] = NullToS(Me.txtDefRptPath)
        ![ardef_report_datasource] = Me.cmbDefDB
        ![ardef_smtp_port] = NullToS(Me.txtDefSMTPPort)
        ![ardef_smtp_server] = NullToS(Me.txtDefSMTPServer)
        ![ardef_smtp_from] = NullToS(Me.txtDefSMTPFrom)
        .Update
        If defID < 0 Then
            defID = ![ardef_id]
            Me.txtDefID = defID
        End If
    End With

SDS_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
SDS_ERR:
    Ehandler Err.Number, Err.Description
    GoTo SDS_END
End Sub

