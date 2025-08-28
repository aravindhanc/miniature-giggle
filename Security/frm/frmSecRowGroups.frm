VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmSecRowGroups 
   Caption         =   "Row Group Access"
   ClientHeight    =   4305
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10035
   ForeColor       =   &H00800000&
   Icon            =   "frmSecRowGroups.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   4305
   ScaleWidth      =   10035
   StartUpPosition =   3  'Windows Default
   Begin VB.ListBox lstMissing 
      ForeColor       =   &H00404080&
      Height          =   2310
      Left            =   4800
      Style           =   1  'Checkbox
      TabIndex        =   21
      Top             =   960
      Width           =   3855
   End
   Begin VB.PictureBox pBox2 
      Align           =   2  'Align Bottom
      Height          =   975
      Left            =   0
      ScaleHeight     =   915
      ScaleWidth      =   9975
      TabIndex        =   4
      Top             =   3330
      Width           =   10035
      Begin VB.ComboBox cmbKey 
         Height          =   315
         Index           =   3
         Left            =   1320
         TabIndex        =   18
         Top             =   480
         Width           =   3855
      End
      Begin VB.ComboBox cmbKey 
         Height          =   315
         Index           =   2
         Left            =   1320
         TabIndex        =   17
         Top             =   480
         Width           =   3855
      End
      Begin VB.ComboBox cmbKey 
         Height          =   315
         Index           =   1
         Left            =   1320
         TabIndex        =   16
         Top             =   480
         Width           =   3855
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "Cancel"
         Height          =   255
         Left            =   5880
         TabIndex        =   15
         Top             =   480
         Width           =   975
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "Save"
         Height          =   255
         Left            =   5880
         TabIndex        =   14
         Top             =   120
         Width           =   975
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "Delete"
         Height          =   255
         Left            =   5640
         TabIndex        =   13
         Top             =   480
         Width           =   975
      End
      Begin VB.CommandButton cmdNew 
         Caption         =   "New"
         Height          =   255
         Left            =   5640
         TabIndex        =   12
         Top             =   120
         Width           =   975
      End
      Begin VB.ComboBox cmbKey 
         Height          =   315
         Index           =   0
         Left            =   1320
         TabIndex        =   11
         Top             =   480
         Width           =   3855
      End
      Begin VB.ComboBox cmbRowType 
         Height          =   315
         Left            =   1320
         TabIndex        =   10
         Top             =   120
         Width           =   3855
      End
      Begin VB.TextBox txtKey 
         BackColor       =   &H0000FFFF&
         Height          =   375
         Left            =   3840
         TabIndex        =   9
         Top             =   360
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.TextBox txtType 
         BackColor       =   &H0000FFFF&
         Height          =   375
         Left            =   3840
         TabIndex        =   8
         Top             =   360
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.TextBox txtID 
         BackColor       =   &H0000FFFF&
         Height          =   375
         Left            =   3720
         TabIndex        =   7
         Top             =   360
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.Label lblRowType 
         Caption         =   "Row Type"
         Height          =   255
         Left            =   120
         TabIndex        =   5
         Top             =   120
         Width           =   975
      End
      Begin VB.Label lblKey 
         Caption         =   "Value"
         Height          =   255
         Left            =   120
         TabIndex        =   6
         Top             =   480
         Width           =   855
      End
   End
   Begin MSDataGridLib.DataGrid dbGrid 
      Align           =   3  'Align Left
      Height          =   2355
      Left            =   0
      TabIndex        =   3
      Top             =   975
      Width           =   4740
      _ExtentX        =   8361
      _ExtentY        =   4154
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
   Begin VB.PictureBox pBox 
      Align           =   1  'Align Top
      Height          =   975
      Left            =   0
      ScaleHeight     =   915
      ScaleWidth      =   9975
      TabIndex        =   0
      Top             =   0
      Width           =   10035
      Begin VB.CommandButton cmdClearAll 
         Caption         =   "Clear All"
         Height          =   375
         Left            =   8760
         TabIndex        =   24
         Top             =   480
         Width           =   1095
      End
      Begin VB.CommandButton cmdSelAll 
         Caption         =   "Select All"
         Height          =   375
         Left            =   8760
         TabIndex        =   23
         Top             =   120
         Width           =   1095
      End
      Begin VB.CommandButton cmdAddMissing 
         Caption         =   "Add 'checked' missing selections"
         Height          =   735
         Left            =   7080
         TabIndex        =   22
         Top             =   120
         Width           =   1575
      End
      Begin VB.ComboBox cmbItemTypes 
         Height          =   315
         Left            =   4680
         TabIndex        =   20
         Top             =   480
         Width           =   2295
      End
      Begin VB.ComboBox cmbRowGroup 
         Height          =   315
         Left            =   2040
         TabIndex        =   2
         Top             =   120
         Width           =   4935
      End
      Begin VB.Label Label1 
         Caption         =   "Missing Items from this group"
         Height          =   255
         Index           =   1
         Left            =   2040
         TabIndex        =   19
         Top             =   480
         Width           =   2295
      End
      Begin VB.Label Label1 
         Caption         =   "Row Group"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   1
         Top             =   120
         Width           =   1335
      End
   End
End
Attribute VB_Name = "frmSecRowGroups"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim grRS                As ADODB.Recordset

Private Sub cmbItemTypes_Click()
    ShowMissing Me.cmbItemTypes.ListIndex
End Sub
Private Sub cmbKey_Click(Index As Integer)
    Dim X           As String
    Dim t           As String
    Dim i           As Long
    Dim l           As Long
    Dim p           As Long
    
    l = CalcLen(Me.cmbKey(Index))
    p = -1
    i = l
    Do Until p > 0 Or i < 1
        If mId$(Me.cmbKey(Index), i, 1) = "(" Then
            p = i
        Else
            i = i - 1
        End If
    Loop
    If p > 0 Then
        X = mId$(Me.cmbKey(Index), p + 1, l - (p + 1))
    Else
        X = ""
    End If
    
    Me.txtKey = X
    
End Sub
Private Sub cmbRowGroup_Click()
    ShowRowGroups
    ShowMissing Me.cmbItemTypes.ListIndex
End Sub
Private Sub cmbRowType_Click()
    Dim i       As Integer
    For i = Me.cmbKey.LBound To Me.cmbKey.UBound
        If i = Me.cmbRowType.ListIndex Then
            Me.cmbKey(i).Visible = True
            Me.cmbKey(i).enabled = True
        Else
            Me.cmbKey(i).Visible = False
        End If
    Next i
    Me.txtType = Me.cmbRowType.ListIndex + 1
End Sub
Private Sub cmdAddMissing_Click()
    If Me.lstMissing.ListCount > 0 Then
        AddCheckedItems
    End If
End Sub
Private Sub cmdCancel_Click()
    SetButtons "CANCEL"
End Sub
Private Sub cmdDelete_Click()
    DeleteGroupRec
    SetButtons "DELETE"
    ShowRowGroups
End Sub
Private Sub AddCheckedItems()
    Dim osp         As VB6MousePointer
    Dim g           As Long
    Dim t           As Long
    Dim k           As Long
    Dim i           As Integer
    Dim p           As Long
    Dim X           As String
    On Error GoTo AGR_ERR
    
    osp = GetMousePointer
    g = Me.txtID
    t = Me.cmbItemTypes.ListIndex + 1
    SetMousePointer vb6Hourglass

    For i = 0 To Me.lstMissing.ListCount - 1
        If Me.lstMissing.Selected(i) Then
            p = InStr(1, Me.lstMissing.List(i), " - ") - 1
            If p > 0 Then
                k = CLng(Left$(Me.lstMissing.List(i), p))
                X = "insert into SecRowAccess " & _
                    "(secrowgroup_id, row_type, row_key) " & _
                    " values(" & g & "," & t & "," & k & ")"
                gDB.Execute X
            End If
        End If
    Next i
    ShowRowGroups
    ShowMissing Me.cmbItemTypes.ListIndex
AGR_END:
    On Error Resume Next
    SetMousePointer osp
    Exit Sub
AGR_ERR:
    Ehandler Err.Number, Err.Description
    GoTo AGR_END
End Sub
Private Sub ShowMissing(grpIdx As Integer)

    Dim rs      As ADODB.Recordset
    Dim cmd     As ADODB.Command
    Dim X       As String
    Dim smp     As VB6MousePointer
    Dim i       As Integer
    Dim r       As Long
    
    On Error GoTo CX_ERR
    smp = GetMousePointer
    Me.lstMissing.clear
    SetMousePointer vb6Hourglass
    
    X = "usp_secMissingRowGroups"
    Set cmd = New ADODB.Command
    Set cmd = SetSQLStoredProc(X, gDB, "@rowGroupID", Me.txtID)
    Set rs = cmd.Execute
    r = grpIdx + 1
    With rs
        Do Until .EOF
            If rs("row_type") = r Then
                Me.lstMissing.AddItem rs("row_key") & " - " & rs("row_desc")
            End If
            .MoveNext
        Loop
        rs.Close
    End With
    
    SetMousePointer smp
        
CX_END:
    On Error Resume Next
    SetMousePointer smp
    Set rs = Nothing
    Set cmd = Nothing
    Exit Sub
CX_ERR:
    Ehandler Err.Number, Err.Description
    GoTo CX_END
End Sub
Private Sub cmdClearAll_Click()
    Dim i As Integer
    With Me.lstMissing
        For i = 0 To .ListCount - 1
            .Selected(i) = False
        Next i
    End With
End Sub
Private Sub cmdNew_Click()
    SetButtons "NEW"
End Sub
Private Sub cmdSave_Click()
    AddGroupRec
    SetButtons "SAVE"
    ShowRowGroups
End Sub
Private Sub cmdSelAll_Click()
    Dim i As Integer
    With Me.lstMissing
        For i = 0 To .ListCount - 1
            .Selected(i) = True
        Next i
    End With
End Sub
Private Sub dbGrid_Click()
    ShowGroupRec
End Sub
Private Sub Form_Activate()
    If gDBIdx <> 0 Then
        MsgBox "You must be signed onto the LIVE database to run this option.", vbInformation, GetAppTitle
        Unload Me
    End If
End Sub
Private Sub Form_Load()
    
    Dim i   As Integer
    
    On Error Resume Next
    
    Me.cmdSave.Left = Me.cmdNew.Left
    Me.cmdSave.Top = Me.cmdNew.Top
    Me.cmdCancel.Left = Me.cmdDelete.Left
    Me.cmdCancel.Top = Me.cmdDelete.Top
    
    Me.cmdSave.height = Me.cmdNew.height
    Me.cmdSave.width = Me.cmdNew.width
    Me.cmdCancel.height = Me.cmdNew.height
    Me.cmdCancel.width = Me.cmdNew.width
    Me.cmdDelete.height = Me.cmdNew.height
    Me.cmdDelete.width = Me.cmdNew.width
    
    With Me.cmbKey
        For i = .LBound + 1 To .UBound
            Me.cmbKey(i).Left = Me.cmbKey(.LBound).Left
            Me.cmbKey(i).Top = Me.cmbKey(.LBound).Top
            Me.cmbKey(i).height = Me.cmbKey(.LBound).height
            Me.cmbKey(i).width = Me.cmbKey(.LBound).width
        Next i
    End With
    
    LoadRowGroups
    LoadRowTypes
    LoadKeyValues
    SetButtons "CANCEL"
    
End Sub
Private Sub Form_Resize()
    Dim w       As Long
    Dim h       As Long
    
    On Error Resume Next
    
    If Me.height < 5085 Then Me.height = 5085
    If Me.width < 10155 Then Me.width = 10155
    w = (Me.width / 2) - 150
    h = Me.height - (Me.dbGrid.Top + Me.pBox2.height + 450)
    
    With Me.dbGrid
        .Top = Me.pBox.height + 50
        .Left = Me.ScaleLeft
        .width = w
        .height = h
        Me.lstMissing.Top = .Top
        Me.lstMissing.Left = w + 50
        Me.lstMissing.width = w + 100
        Me.lstMissing.height = h
    End With
    SetColWidths
End Sub
Private Sub LoadRowGroups()

    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    Dim f           As ADODB.Field
    Dim osp         As VB6MousePointer
    
    osp = GetMousePointer
    rsOpen = False
    On Error GoTo LO_ERR
    
    Set rs = New ADODB.Recordset
    rsSQL = "select * from secRowGroups " & _
        "order by secrowgroup_name"
    SetMousePointer vb6Hourglass
    Me.cmbRowGroup.clear
    rs.Open rsSQL, gDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    
    With rs
        Do Until .EOF
            Me.cmbRowGroup.AddItem ![secrowgroup_name] & " (" & ![secrowgroup_id] & ")"
            .MoveNext
        Loop
    End With
    If Me.cmbRowGroup.ListCount > 0 Then Me.cmbRowGroup.ListIndex = 0
    
LO_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LO_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LO_END
End Sub
Private Sub LoadRowTypes()

    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    Dim f           As ADODB.Field
    Dim osp         As VB6MousePointer
    
    osp = GetMousePointer
    rsOpen = False
    On Error GoTo LO_ERR
    
    Set rs = New ADODB.Recordset
    rsSQL = "select * from secRowTypes " & _
        "order by row_type"
    SetMousePointer vb6Hourglass
    Me.cmbRowType.clear
    Me.cmbItemTypes.clear
    rs.Open rsSQL, gDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    
    With rs
        Do Until .EOF
            Me.cmbRowType.AddItem ![table_name]
            Me.cmbItemTypes.AddItem ![table_name]
            .MoveNext
        Loop
    End With
    If Me.cmbRowType.ListCount > 0 Then
        Me.cmbRowType.ListIndex = 0
        Me.cmbItemTypes.ListIndex = 0
    End If
    
LO_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LO_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LO_END
End Sub
Private Sub LoadKeyValues()

    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    Dim kIdx        As Integer
    Dim osp         As VB6MousePointer
    
    osp = GetMousePointer
    rsOpen = False
    On Error GoTo LKV_ERR
    
'   Customer market
    kIdx = 0
    Me.cmbKey(kIdx).clear
    Set rs = New ADODB.Recordset
    rsSQL = "select * from vwLK_CUSTOMER_MARKET order by description"
    rs.Open rsSQL, gDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs
        Do Until .EOF
            Me.cmbKey(kIdx).AddItem ![Description] & " (" & ![id] & ")"
            .MoveNext
        Loop
        rs.Close
    End With
    Set rs = Nothing
    
'   Brand
    kIdx = 1
    Me.cmbKey(kIdx).clear
    Set rs = New ADODB.Recordset
    rsSQL = "select * from vwLK_BRAND_TYPE order by description"
    rs.Open rsSQL, gDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs 'Brands must include 0 or undefined
        Me.cmbKey(kIdx).AddItem "{Undefined} (0)"
        Do Until .EOF
            Me.cmbKey(kIdx).AddItem ![Description] & " (" & ![id] & ")"
            .MoveNext
        Loop
        rs.Close
    End With
    Set rs = Nothing
    
'   Office
    kIdx = 2
    Me.cmbKey(kIdx).clear
    Set rs = New ADODB.Recordset
    rsSQL = "select office_name,office_id from office order by office_name"
    rs.Open rsSQL, gDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs
        Do Until .EOF
            Me.cmbKey(kIdx).AddItem ![office_name] & " (" & ![office_id] & ")"
            .MoveNext
        Loop
        rs.Close
    End With
    Set rs = Nothing
    
'   Department
    kIdx = 3
    Me.cmbKey(kIdx).clear
    Set rs = New ADODB.Recordset
    rsSQL = "select department.office_id,office_name,department,department_id " & _
        "from office inner join department on office.office_id=department.office_id " & _
        "order by office_name,department"
    rs.Open rsSQL, gDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs
        Do Until .EOF
            Me.cmbKey(kIdx).AddItem ![office_name] & "-" & ![department] & _
                " (" & ![department_id] & ")"
            .MoveNext
        Loop
        rs.Close
    End With
    Set rs = Nothing
    
LKV_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LKV_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LKV_END
End Sub
Private Sub ShowRowGroups()

    Dim X           As String
    Dim t           As String
    Dim i           As Long
    Dim l           As Long
    Dim p           As Long
    Dim osp         As VB6MousePointer
    
    On Error GoTo SRG_ERR
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    
    l = CalcLen(Me.cmbRowGroup)
    p = -1
    i = l
    Do Until p > 0 Or i < 1
        If mId$(Me.cmbRowGroup, i, 1) = "(" Then
            p = i
        Else
            i = i - 1
        End If
    Loop
    If p > 0 Then
        X = mId$(Me.cmbRowGroup, p + 1, l - (p + 1))
    Else
        X = ""
    End If
    
    Me.txtID = X
    
    t = "select table_name, fieldDesc, row_type, " & _
        "row_key, secrowgroup_id " & _
        "from vw_secRowGroups " & _
        "where secrowgroup_id=" & X
    t = t & " order by row_type, fieldDesc"
    Set grRS = New ADODB.Recordset
    grRS.Open t, gDB, adOpenKeyset, adLockReadOnly
    Set Me.dbGrid.DataSource = grRS
    SetColWidths
SRG_END:
    On Error Resume Next
    SetMousePointer osp
    Exit Sub
SRG_ERR:
    Ehandler Err.Number, Err.Description
    GoTo SRG_END
End Sub
Private Sub ShowGroupRec()
    With Me.dbGrid
        Me.txtID = intNullToZero(.Columns(4).Value)
        Me.txtKey = intNullToZero(.Columns(3).Value)
        Me.txtType = intNullToZero(.Columns(2).Value)
    End With
    Me.cmbRowType.ListIndex = CInt(Me.txtType) - 1
    SetButtons "CLICK"
End Sub
Private Sub AddGroupRec()
    Dim osp         As VB6MousePointer
    Dim X           As String
    On Error GoTo AGR_ERR
    
    osp = GetMousePointer
    X = "insert into SecRowAccess " & _
        "(secrowgroup_id, row_type, row_key) " & _
        " values(" & Me.txtID & "," & Me.txtType & "," & _
                Me.txtKey & ")"
    SetMousePointer vb6Hourglass
    gDB.Execute X
    
AGR_END:
    On Error Resume Next
    SetMousePointer osp
    Exit Sub
AGR_ERR:
    Ehandler Err.Number, Err.Description
    GoTo AGR_END
End Sub
Private Sub DeleteGroupRec()
    Dim osp         As VB6MousePointer
    Dim X           As String
    On Error GoTo DGR_ERR
    
    osp = GetMousePointer
    X = "delete from SecRowAccess where " & _
        "secrowgroup_id=" & Me.txtID & _
        " and row_type=" & Me.txtType & _
        " and row_key=" & Me.txtKey
    
    SetMousePointer vb6Hourglass
    gDB.Execute X
    
DGR_END:
    On Error Resume Next
    SetMousePointer osp
    Exit Sub
DGR_ERR:
    Ehandler Err.Number, Err.Description
    GoTo DGR_END
End Sub
Private Sub SetButtons(bKey As String)

    Dim i   As Integer
    
    Me.cmdSave.Visible = False
    Me.cmdCancel.Visible = False
    Me.cmdDelete.Visible = False
    Me.cmdNew.Visible = False
    Me.lblKey.enabled = False
    Me.lblRowType.enabled = False
    For i = Me.cmbKey.LBound To Me.cmbKey.UBound
        Me.cmbKey(i).enabled = False
    Next i
    Me.cmbRowType.enabled = False
    
    Select Case bKey
        Case "NEW"
            Me.cmdSave.Visible = True
            Me.cmdCancel.Visible = True
            Me.lblKey.enabled = True
            Me.lblRowType.enabled = True
            i = Me.cmbRowType.ListIndex
            Me.cmbKey(i).enabled = True
            Me.cmbRowType.enabled = True
        Case "SAVE"
            Me.cmdDelete.Visible = True
            Me.cmdNew.Visible = True
        Case "DELETE"
            Me.cmdNew.Visible = True
        Case "CANCEL"
            Me.cmdNew.Visible = True
        Case "CLICK"
            Me.cmdDelete.Visible = True
            Me.cmdNew.Visible = True
    End Select
    
End Sub
Private Sub SetColWidths()
    Dim w       As Long
    If Me.width < 6945 Then Me.width = 6945
    With Me.dbGrid
        If .Columns.count = 5 Then
            w = (.width / 2) - 200
            .Columns(0).width = w
            .Columns(1).width = w
            .Columns(2).width = 0
            .Columns(3).width = 0
            .Columns(4).width = 0
        End If
    End With
End Sub
