VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Begin VB.Form frmQryToText 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Save SQL Query"
   ClientHeight    =   3000
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5775
   Icon            =   "frmQryToText.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3000
   ScaleWidth      =   5775
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtODBCTimeout 
      Height          =   285
      Left            =   3600
      Locked          =   -1  'True
      TabIndex        =   8
      Text            =   "5400"
      Top             =   1530
      Width           =   735
   End
   Begin VB.CheckBox chkDel1st 
      Caption         =   "Delete existing file?"
      Height          =   255
      Left            =   120
      TabIndex        =   6
      Top             =   1560
      Width           =   1815
   End
   Begin VB.CommandButton cmdCreate 
      Caption         =   "Command1"
      Height          =   375
      Left            =   3360
      TabIndex        =   12
      Top             =   2040
      Width           =   1695
   End
   Begin VB.TextBox txtQTxt 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   4440
      TabIndex        =   0
      Top             =   720
      Visible         =   0   'False
      Width           =   255
   End
   Begin MSComctlLib.ProgressBar ProgressBar1 
      Height          =   375
      Left            =   120
      TabIndex        =   7
      Top             =   2520
      Width           =   5535
      _ExtentX        =   9763
      _ExtentY        =   661
      _Version        =   393216
      Appearance      =   1
   End
   Begin VB.ComboBox cmbOutType 
      Height          =   315
      Left            =   1800
      TabIndex        =   5
      Top             =   240
      Width           =   3255
   End
   Begin VB.CommandButton cmdBrowse 
      Caption         =   "..."
      Height          =   255
      Left            =   5280
      TabIndex        =   3
      ToolTipText     =   "Browse"
      Top             =   1080
      Width           =   375
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   5160
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.TextBox txtOutFile 
      Height          =   285
      Left            =   120
      TabIndex        =   2
      Top             =   1080
      Width           =   4935
   End
   Begin VB.TextBox txtQ 
      ForeColor       =   &H00004080&
      Height          =   1695
      Left            =   120
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   11
      Text            =   "frmQryToText.frx":014A
      Top             =   720
      Width           =   5535
   End
   Begin MSForms.SpinButton spinODBC 
      Height          =   255
      Left            =   4440
      TabIndex        =   9
      Top             =   1560
      Width           =   615
      Size            =   "1085;450"
      Min             =   10
      Max             =   7200
      Position        =   10
      SmallChange     =   10
   End
   Begin VB.Label Label1 
      Caption         =   "Timeout (sec)"
      Height          =   255
      Index           =   2
      Left            =   2160
      TabIndex        =   10
      Top             =   1560
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "Output Format"
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   4
      Top             =   240
      Width           =   1335
   End
   Begin VB.Label Label1 
      Caption         =   "File Name"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   1
      Top             =   720
      Width           =   1335
   End
End
Attribute VB_Name = "frmQryToText"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim qRS             As ADODB.Recordset
Dim qcRS            As ADODB.Recordset
Dim qRSOpen         As Boolean
Dim gExcelApp       As Object
Dim gExcelApp_Set   As Boolean
Dim tConn           As String
Dim tDB             As ADODB.Connection

Property Let ConnectionString(dbCstr As String)
    tConn = dbCstr
End Property
Private Sub Form_Unload(Cancel As Integer)
    Set tDB = Nothing
End Sub
Private Sub spinODBC_Change()
    Me.txtODBCTimeout = Me.spinODBC.Value
    tDB.CommandTimeout = CLng(Me.txtODBCTimeout)
End Sub
Private Sub cmbOutType_Click()
    Select Case Me.cmbOutType.ListIndex
        Case 0
            Me.cmdCreate.Caption = "Create Text File"
        Case 1
            Me.cmdCreate.Caption = "Create Workbook"
    End Select
End Sub
Private Sub cmdBrowse_Click()
    On Error GoTo CB_END
    With Me.CommonDialog1
        Select Case Me.cmbOutType.ListIndex
            Case 0
                .DialogTitle = "Text File Location"
                .DefaultExt = ".TXT"
                .Filter = CreateFilterString( _
                    "Text", "*.TXT", _
                    "Comma separated", "*.CSV", _
                    "All Files", "*.*")
            Case 1
                .DialogTitle = "Workbook Location"
                .DefaultExt = ".XLS"
                .Filter = CreateFilterString( _
                    "Excel Files", "*.XLS", _
                    "All Files", "*.*")
        End Select
        .fileName = Me.txtOutFile
        .CancelError = True
        .ShowOpen
        Me.txtOutFile = .fileName
    End With
CB_END:
    Exit Sub
End Sub
Private Sub cmdCreate_Click()

    Dim mResp       As Integer
    
    If CalcLen(Me.txtOutFile) < 1 Then
        MsgBox "Output file name has not been entered.", vbInformation, GetAppTitle
        mResp = vbNo
    Else
        mResp = MsgBox("Create " & Me.txtOutFile & "?", _
                vbQuestion + vbYesNo + vbDefaultButton1, App.title)
    End If
    If mResp = vbYes Then
        If Len(Dir(Me.txtOutFile)) > 0 Then
            If Me.chkDel1st = 1 Then
                Kill Me.txtOutFile
            Else
                MsgBox "Output file already exists.", vbInformation, App.title
                GoTo CC_END
            End If
        End If
        
        RunQuery
        
    End If
    
CC_END:
    Exit Sub
CC_ERR:
    MsgBox Err.Description, vbInformation, "Error: " & Err.Number
    GoTo CC_END
End Sub
Private Sub RunQuery()

    Dim nRecs       As Long
    Dim osp         As VB6MousePointer
    Dim tRecs       As Long
    
    On Error GoTo RQT_ERR
    osp = GetMousePointer
    SetMousePointer vbHourglass
    
    qRSOpen = False
    Set qRS = New ADODB.Recordset
    qRS.Open Me.txtQTxt.Text, tDB, adOpenKeyset, adLockReadOnly
    qRSOpen = True
    
    nRecs = 0
    tRecs = 0
    Set qcRS = qRS.Clone
    If qcRS.RecordCount > 0 Then
        With qcRS
            .MoveLast
            tRecs = qcRS.RecordCount
            .Close
        End With
        Set qcRS = Nothing
    End If
    
    If tRecs > 0 Then
        With Me.ProgressBar1
            .Min = 0
            .Value = 0
            .Max = tRecs
            .Visible = True
        End With
        
        Select Case Me.cmbOutType.ListIndex
            Case 0
                OutputToText nRecs, tRecs
            Case 1
                OutputToExcel nRecs, tRecs
        End Select
        
        Me.ProgressBar1.Visible = False
        
    End If
    
    SetMousePointer osp
    
    If nRecs > 0 Then
        MsgBox Me.txtOutFile & " created." & _
            vbCrLf & vbCrLf & "Total rows=" & nRecs, vbInformation, App.title
    Else
        MsgBox "No rows found.", vbInformation, App.title
    End If
    
RQT_END:
    On Error Resume Next
    SetMousePointer osp
    If qRSOpen Then
        qRSOpen = False
        qRS.Close
    End If
    Set qRS = Nothing
    Exit Sub
    
RQT_ERR:
    Ehandler Err.Number, Err.Description
    GoTo RQT_END
End Sub
Private Sub OutputToText(nRecs As Long, tRecs As Long)

    Dim f           As ADODB.Field
    Dim fc          As Long
    Dim ofOpen      As Boolean
    Dim i           As Integer
    Dim x           As String
    Dim bpos        As Long
    Dim osp         As VB6MousePointer
    
    Const q         As String * 1 = """"
    
    On Error GoTo OTT_ERR
    osp = GetMousePointer
    SetMousePointer vbHourglass
    nRecs = 0
    
    ofOpen = False
    fc = FreeFile()
    Open Me.txtOutFile For Binary As #fc
    ofOpen = True
    bpos = 1
    
    With qRS
        If Not .EOF Then
            x = ""
            i = 0
            For Each f In .fields
                If i > 0 Then x = x & vbTab
                x = x & f.Name
                i = i + 1
            Next
            x = x & vbCrLf
            Put #fc, bpos, x
            bpos = bpos + Len(x)
        End If
        Do Until .EOF
            x = ""
            i = 0
            For Each f In .fields
                If i > 0 Then x = x & vbTab
                x = x & f.Value
                i = i + 1
            Next
            x = x & vbCrLf
            Put #fc, bpos, x
            bpos = bpos + Len(x)
            nRecs = nRecs + 1
            Me.ProgressBar1.Value = nRecs
            .MoveNext
        Loop
    End With
    
OTT_END:
    On Error Resume Next
    SetMousePointer osp
    If ofOpen Then
        ofOpen = False
        Close #fc
    End If
    Exit Sub
OTT_ERR:
    MsgBox Err.Description, vbCritical, "Error: " & Err.Number
    GoTo OTT_END
End Sub
Private Sub OutputToExcel(nRecs As Long, tRecs As Long)

    Dim f           As ADODB.Field
    Dim wbOpen      As Boolean
    Dim i           As Integer
    Dim x           As String
    
    Dim rw          As Long
    Dim cl          As Long
    
    Dim osp         As VB6MousePointer
    
    On Error GoTo OTE_ERR
    osp = GetMousePointer
    SetMousePointer vbHourglass
    
    nRecs = 0
    gExcelApp_Set = False
    Set gExcelApp = Nothing
    
    wbOpen = False
    Set gExcelApp = CreateObject("Excel.Application")
    gExcelApp_Set = True
    gExcelApp.Visible = False
    gExcelApp.Workbooks.Add
    wbOpen = True
    
    rw = 1
    With qRS
        cl = 1
        If Not .EOF Then
            For Each f In .fields
                gExcelApp.Cells(rw, cl).Value = f.Name
                cl = cl + 1
            Next
            rw = rw + 1
        End If
        Do Until .EOF
            cl = 1
            For Each f In .fields
                Select Case f.Type
                    Case adDate, adDBDate, adDBTimeStamp
                        gExcelApp.Cells(rw, cl).Value = _
                               Format(NullToS(f.Value), "dd mmm yyyy")
                    Case Else
                        gExcelApp.Cells(rw, cl).Value = _
                                CStr(NullToS(f.Value))
                End Select
                cl = cl + 1
            Next
            nRecs = nRecs + 1
            Me.ProgressBar1.Value = nRecs
            .MoveNext
            rw = rw + 1
        Loop
    End With
    
OTE_END:
    On Error Resume Next
    SetMousePointer osp
    If wbOpen Then
        wbOpen = False
        With gExcelApp
            .ActiveWorkbook.SaveAs fileName:=Me.txtOutFile _
            , FileFormat:=xlNormal, Password:="", WriteResPassword:="", _
            ReadOnlyRecommended:=False, CreateBackup:=False
            .Quit
        End With
    End If
    If gExcelApp_Set Then
        gExcelApp_Set = False
        Set gExcelApp = Nothing
    End If
    Exit Sub
OTE_ERR:
    MsgBox Err.Description, vbCritical, "Error: " & Err.Number
    GoTo OTE_END
End Sub
Private Sub Form_Load()

    On Error GoTo FL_ERR
    
    If CalcLen(tConn) < 1 Then
        tConn = gDB.ConnectionString
    End If
    Set tDB = New ADODB.Connection
    tDB.Open tConn
    tDB.CursorLocation = adUseClient
    
    With Me.cmbOutType
        .clear
        .AddItem "MS-DOS Text"
        .AddItem "Microsoft Excel Workbook"
        .ListIndex = 1
    End With
    Me.chkDel1st = 1
    Me.ProgressBar1.Visible = False
    Me.txtODBCTimeout = 5400
    Me.spinODBC.Value = 5400
    If gCrystalDebugMode Then
        With Me.txtQ
            .Visible = True
            .Top = Me.ProgressBar1.Top + Me.ProgressBar1.height + 50
            .Left = Me.ProgressBar1.Left
            .width = Me.ProgressBar1.width
            Me.height = Me.height + .height + 150
        End With
    Else
        Me.txtQ.Visible = False
    End If
FL_END:
    Exit Sub
FL_ERR:
    Ehandler Err.Number, Err.Description
End Sub

