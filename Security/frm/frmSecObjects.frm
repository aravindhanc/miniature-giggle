VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmSecObjects 
   Caption         =   "Access Objects"
   ClientHeight    =   7425
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7380
   Icon            =   "frmSecObjects.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   7425
   ScaleWidth      =   7380
   Begin VB.PictureBox pBox 
      Align           =   2  'Align Bottom
      Height          =   3975
      Index           =   1
      Left            =   0
      ScaleHeight     =   3915
      ScaleWidth      =   7320
      TabIndex        =   3
      Top             =   3450
      Width           =   7380
      Begin VB.ComboBox cmbInDB 
         Height          =   315
         Left            =   1800
         TabIndex        =   40
         Top             =   2640
         Width           =   1575
      End
      Begin VB.CheckBox chkDeveloper 
         Alignment       =   1  'Right Justify
         Caption         =   "Restrict to Developer Only?"
         DataField       =   "disabled"
         DataSource      =   "datPrimaryRS"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   3480
         TabIndex        =   38
         Top             =   2640
         Width           =   2775
      End
      Begin VB.TextBox txtSortOrder 
         DataField       =   "group_name"
         DataSource      =   "datPrimaryRS"
         Height          =   285
         Left            =   1800
         TabIndex        =   36
         Top             =   3360
         Width           =   1695
      End
      Begin VB.CheckBox chkRestrict 
         Caption         =   "Restrict at Object Level?"
         Height          =   255
         Left            =   120
         TabIndex        =   35
         Top             =   3360
         Width           =   2415
      End
      Begin VB.CheckBox chkMulti 
         Alignment       =   1  'Right Justify
         Caption         =   "Allow multiple copies of this form?"
         DataField       =   "disabled"
         DataSource      =   "datPrimaryRS"
         Height          =   315
         Left            =   3360
         TabIndex        =   34
         Top             =   3360
         Width           =   2895
      End
      Begin VB.TextBox txtRptSubDir 
         DataField       =   "group_name"
         DataSource      =   "datPrimaryRS"
         Height          =   285
         Left            =   1800
         TabIndex        =   32
         Top             =   2280
         Width           =   4455
      End
      Begin VB.TextBox txtTriggerID 
         BackColor       =   &H0000FFFF&
         Height          =   285
         Left            =   1440
         TabIndex        =   31
         TabStop         =   0   'False
         Text            =   "Text1"
         Top             =   120
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.ComboBox cmbReportTrigger 
         ForeColor       =   &H00800000&
         Height          =   315
         Left            =   1800
         TabIndex        =   29
         Top             =   1920
         Width           =   4455
      End
      Begin MSComctlLib.ImageCombo icmbImage 
         Height          =   330
         Left            =   1800
         TabIndex        =   25
         Top             =   3000
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   582
         _Version        =   393216
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         ImageList       =   "ImageList1"
      End
      Begin VB.CommandButton cmdShowDep 
         Caption         =   "D"
         Height          =   255
         Index           =   1
         Left            =   6720
         TabIndex        =   12
         ToolTipText     =   "Order by Description"
         Top             =   1560
         Width           =   255
      End
      Begin VB.CommandButton cmdShowDep 
         Caption         =   "T"
         Height          =   255
         Index           =   0
         Left            =   6480
         TabIndex        =   11
         ToolTipText     =   "Order by object type"
         Top             =   1560
         Width           =   255
      End
      Begin VB.ComboBox cmbDepObj 
         ForeColor       =   &H00000080&
         Height          =   315
         Left            =   1800
         TabIndex        =   10
         Top             =   1560
         Width           =   4455
      End
      Begin VB.TextBox txtDepID 
         BackColor       =   &H0000FFFF&
         Height          =   285
         Left            =   1200
         TabIndex        =   23
         TabStop         =   0   'False
         Text            =   "Text1"
         Top             =   120
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "Save"
         Height          =   375
         Left            =   6480
         TabIndex        =   13
         Top             =   120
         Width           =   735
      End
      Begin VB.CommandButton cmdNew 
         Caption         =   "New"
         Height          =   375
         Left            =   6480
         TabIndex        =   14
         Top             =   720
         Width           =   735
      End
      Begin VB.TextBox txtObjType 
         BackColor       =   &H0000FFFF&
         Height          =   285
         Left            =   960
         TabIndex        =   15
         TabStop         =   0   'False
         Text            =   "Text1"
         Top             =   120
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.ComboBox cmbObjType 
         ForeColor       =   &H00800000&
         Height          =   315
         Left            =   3240
         TabIndex        =   5
         Top             =   120
         Width           =   1695
      End
      Begin VB.TextBox txtComment 
         DataField       =   "group_name"
         DataSource      =   "datPrimaryRS"
         Height          =   285
         Left            =   1800
         TabIndex        =   9
         Top             =   1200
         Width           =   4455
      End
      Begin VB.TextBox txtDefDesc 
         DataField       =   "group_name"
         DataSource      =   "datPrimaryRS"
         Height          =   285
         Left            =   1800
         TabIndex        =   8
         ToolTipText     =   "Double-click to default to object name"
         Top             =   840
         Width           =   4455
      End
      Begin VB.TextBox txtObjName 
         DataField       =   "group_name"
         DataSource      =   "datPrimaryRS"
         Height          =   285
         Left            =   1800
         TabIndex        =   7
         Top             =   480
         Width           =   4455
      End
      Begin VB.TextBox txtID 
         DataField       =   "group_id"
         DataSource      =   "datPrimaryRS"
         Enabled         =   0   'False
         Height          =   285
         Left            =   1800
         Locked          =   -1  'True
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   120
         Width           =   735
      End
      Begin VB.CheckBox chkDisabled 
         Alignment       =   1  'Right Justify
         Caption         =   "Disabled?"
         DataField       =   "disabled"
         DataSource      =   "datPrimaryRS"
         Height          =   315
         Left            =   5040
         TabIndex        =   6
         Top             =   120
         Width           =   1215
      End
      Begin MSComctlLib.ImageCombo icmbSelImage 
         Height          =   330
         Left            =   5280
         TabIndex        =   26
         Top             =   3000
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   582
         _Version        =   393216
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         ImageList       =   "ImageList1"
      End
      Begin VB.Label Label1 
         Caption         =   "In Database"
         Height          =   255
         Left            =   120
         TabIndex        =   39
         Top             =   2640
         Width           =   1215
      End
      Begin VB.Label lblSortOrder 
         Caption         =   "Menu Sort Order"
         Height          =   255
         Left            =   120
         TabIndex        =   37
         Top             =   3360
         Width           =   1575
      End
      Begin VB.Label lblRptSubDir 
         Caption         =   "Report Sub-Folder"
         Height          =   255
         Left            =   120
         TabIndex        =   33
         Top             =   2295
         Width           =   1575
      End
      Begin VB.Label lblTrigger 
         Caption         =   "Report Trigger"
         Height          =   255
         Left            =   120
         TabIndex        =   30
         Top             =   1920
         Width           =   1455
      End
      Begin VB.Label lblSelImage 
         Caption         =   "Selected Menu Icon/Image"
         Height          =   255
         Left            =   2880
         TabIndex        =   28
         Top             =   3000
         Width           =   2295
      End
      Begin VB.Label lblImage 
         Caption         =   "Menu Icon/Image"
         Height          =   255
         Left            =   120
         TabIndex        =   27
         Top             =   3000
         Width           =   1455
      End
      Begin VB.Label lblDepends 
         Caption         =   "Depends on Object"
         Height          =   255
         Left            =   120
         TabIndex        =   24
         Top             =   1560
         Width           =   1455
      End
      Begin VB.Label lblNewOld 
         Alignment       =   1  'Right Justify
         Caption         =   "Existing"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   255
         Left            =   6360
         TabIndex        =   22
         Top             =   1200
         Width           =   855
      End
      Begin VB.Label lblType 
         Caption         =   "Type"
         Height          =   255
         Left            =   2640
         TabIndex        =   21
         Top             =   120
         Width           =   495
      End
      Begin VB.Label lblComment 
         Caption         =   "Comment"
         Height          =   255
         Left            =   120
         TabIndex        =   20
         Top             =   1215
         Width           =   1215
      End
      Begin VB.Label lblDefDesc 
         Caption         =   "Default Description"
         Height          =   255
         Left            =   120
         TabIndex        =   19
         Top             =   855
         Width           =   1455
      End
      Begin VB.Label lblObjName 
         Caption         =   "Object Name"
         Height          =   255
         Left            =   120
         TabIndex        =   18
         Top             =   495
         Width           =   1215
      End
      Begin VB.Label lblObjID 
         Caption         =   "Object ID"
         Height          =   255
         Left            =   120
         TabIndex        =   17
         Top             =   120
         Width           =   855
      End
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   6480
      Top             =   480
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   393216
   End
   Begin MSDataGridLib.DataGrid grdObj 
      Height          =   1935
      Left            =   120
      TabIndex        =   2
      Top             =   600
      Width           =   6015
      _ExtentX        =   10610
      _ExtentY        =   3413
      _Version        =   393216
      AllowUpdate     =   0   'False
      Appearance      =   0
      BorderStyle     =   0
      HeadLines       =   1
      RowHeight       =   15
      RowDividerStyle =   0
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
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
   Begin VB.Frame frameImages 
      Height          =   975
      Left            =   4440
      TabIndex        =   16
      Top             =   720
      Visible         =   0   'False
      Width           =   615
      Begin VB.Image Image1 
         Height          =   375
         Index           =   0
         Left            =   120
         Top             =   240
         Width           =   375
      End
   End
   Begin VB.PictureBox pBox 
      Align           =   1  'Align Top
      Height          =   495
      Index           =   0
      Left            =   0
      ScaleHeight     =   435
      ScaleWidth      =   7320
      TabIndex        =   0
      Top             =   0
      Width           =   7380
      Begin MSComctlLib.Toolbar bBar 
         Height          =   390
         Left            =   0
         TabIndex        =   1
         Top             =   0
         Width           =   3915
         _ExtentX        =   6906
         _ExtentY        =   688
         ButtonWidth     =   609
         ButtonHeight    =   582
         ImageList       =   "ImageList1"
         _Version        =   393216
         BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
            NumButtons      =   12
            BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "allobjects"
               Object.ToolTipText     =   "All Objects"
            EndProperty
            BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "menudefs"
               Object.ToolTipText     =   "List Menu definitions"
            EndProperty
            BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "menus"
               Object.ToolTipText     =   "List Menus"
            EndProperty
            BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "menutopics"
               Object.ToolTipText     =   "List Menu Topics"
            EndProperty
            BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "form"
               Object.ToolTipText     =   "List Forms"
            EndProperty
            BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "report"
               Object.ToolTipText     =   "List Reports"
            EndProperty
            BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "application"
               Object.ToolTipText     =   "List defined Modules/Applications"
            EndProperty
            BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Style           =   3
            EndProperty
            BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Style           =   3
            EndProperty
            BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Style           =   3
            EndProperty
            BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "oorder"
               Object.ToolTipText     =   "Object Name order"
            EndProperty
            BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "norder"
               Object.ToolTipText     =   "Object Description order"
            EndProperty
         EndProperty
      End
   End
End
Attribute VB_Name = "frmSecObjects"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim WithEvents objRS    As ADODB.Recordset
Attribute objRS.VB_VarHelpID = -1
Dim depRS               As ADODB.Recordset
Dim depRSRecs           As Long
Dim triggerRS           As ADODB.Recordset
Dim viewOrder           As Long
Dim bclickIDX           As Long
Dim dClickIdx           As Long

Const cCaptionTxt       As String = _
        "Access Objects"
        
Private Sub bBar_ButtonClick(ByVal Button As MSComctlLib.Button)
    If Button.Key = "oorder" Then
        viewOrder = 0
        SetDataGrid
    Else
        If Button.Key = "norder" Then
            viewOrder = 1
            SetDataGrid
        Else
            ShowGridFromButton Button.Key
        End If
    End If
End Sub
Private Sub cmbDepObj_Click()
    SettxtDepID
End Sub
Private Sub cmbObjType_Click()
    Me.txtObjType = Me.cmbObjType.ListIndex
    SetVisControls CLng(Me.cmbObjType.ListIndex)
End Sub
Private Sub cmbReportTrigger_Click()
    SetCmbTrigger
End Sub
Private Sub cmdNew_Click()
    ClearObjFields
    SetNewOldLabel 2
    Me.cmbObjType.SetFocus
End Sub
Private Sub cmdSave_Click()
    SaveSecObject
End Sub
Private Sub SaveSecObject()

    Dim rs          As ADODB.Recordset
    Dim rsSQL       As String
    Dim rsOpen      As Boolean
    
    Dim mResp       As Integer
    Dim x           As String
    Dim oID         As Long
    Dim so          As Long
    Dim osp         As VB6MousePointer
    
    osp = GetMousePointer
    rsOpen = False
    On Error GoTo SSO_ERR

    If CalcLen(Me.txtObjName) < 1 Then
        MsgBox "Object name not entered.", vbInformation, GetAppTitle
        Me.txtObjName.SetFocus
        GoTo SSO_END
    End If
    If CalcLen(Me.txtDefDesc) < 1 Then
        MsgBox "Default description not entered.", vbInformation, GetAppTitle
        Me.txtDefDesc.SetFocus
        GoTo SSO_END
    End If
    If 1 = 2 Then
        If intNullToZero(Me.txtObjType) = 0 Then
            x = "Do you want to save this entry without a " & _
                "valid object type assignment?"
            mResp = MsgBox(x, vbOKCancel + vbDefaultButton2 + vbQuestion, GetAppTitle)
            If mResp = vbCancel Then
                Me.cmbObjType.SetFocus
                GoTo SSO_END
            End If
        End If
    End If
    oID = intNullToZero(Me.txtID)
    rsSQL = "select * from SecObjects where obj_id="
    If oID = 0 Then
        rsSQL = rsSQL & "-1"
    Else
        rsSQL = rsSQL & oID
    End If
    so = intNullToZero(Me.txtSortOrder)
    
    SetMousePointer vb6Hourglass
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gDB, adOpenDynamic, adLockOptimistic
    rsOpen = True
    
    With rs
        If oID = 0 Then
            .AddNew
        Else
            If .EOF Then
                MsgBox "Unexpected end of file when locating obj_id=" & oID, vbCritical, GetAppTitle
                GoTo SSO_END
            End If
        End If
        ![obj_type] = Me.txtObjType
        ![obj_name] = Me.txtObjName
        ![obj_default_desc] = Me.txtDefDesc
        ![obj_comment] = NullToS(Me.txtComment)
        ![obj_depends_id] = intNullToZero(Me.txtDepID)
        ![obj_image] = intNullToZero(Me.icmbImage.Text)
        ![obj_selectedimage] = intNullToZero(Me.icmbSelImage.Text)
        ![obj_report_subdir] = NullToS(Me.txtRptSubDir)
        ![trigger_id] = intNullToZero(Me.txtTriggerID)
        ![server_mode_id] = Me.cmbInDB.ListIndex
        If Me.chkMulti = 1 Then
            ![obj_multi] = True
        Else
            ![obj_multi] = False
        End If
        If Me.chkDisabled = 1 Then
            ![disabled] = True
        Else
            ![disabled] = False
        End If
        If Me.chkRestrict = 1 Then
            ![restricted] = True
        Else
            ![restricted] = False
        End If
        If Me.chkDeveloper = 1 Then
            ![developer] = True
        Else
            ![developer] = False
        End If
        ![obj_sort_order] = so
        .Update
        If oID = 0 Then
            Me.txtID = ![obj_id]
            If bclickIDX > 0 Then
                bclickIDX = Me.cmbObjType.ListIndex
            End If
        End If
        .Close
        rsOpen = False
    End With
    
    SetNewOldLabel 1
    If oID = 0 Then SetDataGrid
    
SSO_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
SSO_ERR:
    Ehandler Err.Number, Err.Description
    GoTo SSO_END
End Sub
Private Sub cmdShowDep_Click(Index As Integer)
    If dClickIdx <> Index Then
        dClickIdx = Index
        LoadDepRS True
    End If
End Sub
Private Sub Form_Activate()
    If gDBIdx <> 0 Then
        MsgBox "You must be signed onto the LIVE database to run this option.", vbInformation, GetAppTitle
        Unload Me
    End If
End Sub
Private Sub Form_Load()
    bclickIDX = 0
    dClickIdx = 0
    depRSRecs = 0
    viewOrder = 0
    LoadImageList
    LoadTriggers
    SetCommandButtons
    SetImageCombo
    SetNewOldLabel 0
    With Me.cmbInDB
        .clear
        .AddItem "All"
        .AddItem "Odyssey"
        .AddItem "Warehouse"
    End With
    With Me.cmbObjType
        .clear
        .AddItem "Menu Definition"
        .AddItem "Menu"
        .AddItem "Menu Topic"
        .AddItem "Form"
        .AddItem "Report"
        .AddItem "Module or Application"
        .ListIndex = 3
    End With
    LoadDepRS True
    ClearObjFields
    ShowGridFromButton "xyzzy 2787^TTG"
End Sub
Private Sub LoadTriggers()
    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    Dim osp         As VB6MousePointer
    Dim f           As ADODB.Field
    
    On Error GoTo LAM_ERR
    rsOpen = False
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    
    rsSQL = "select * from secReportTriggers order by trigger_id"
    
    Set rs = New ADODB.Recordset
    Set triggerRS = New ADODB.Recordset
    rs.Open rsSQL, gDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    Me.cmbReportTrigger.clear
    With rs
        If Not .EOF Then
            For Each f In .Fields
                triggerRS.Fields.Append f.Name, f.Type, f.DefinedSize, adFldMayBeNull
            Next
            triggerRS.Open
            triggerRS.AddNew
            triggerRS.Fields(0) = 0
            triggerRS.Fields(1) = "No trigger"
            Me.cmbReportTrigger.AddItem "No trigger"
            triggerRS.Update
            Do Until .EOF
                triggerRS.AddNew
                For Each f In .Fields
                    triggerRS.Fields(f.Name) = f.Value
                Next
                Me.cmbReportTrigger.AddItem ![trigger_desc]
                triggerRS.Update
                .MoveNext
            Loop
        End If
    End With
    If intNullToZero(Me.txtTriggerID) > 0 Then
        SetTrigger
    End If
    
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
Private Sub SetTrigger()
    Dim b       As Boolean
    On Error Resume Next
    b = False
    With triggerRS
        .MoveFirst
        Do Until .EOF Or b
            If Me.txtTriggerID = ![trigger_id] Then
                b = True
                Me.cmbReportTrigger = ![trigger_desc]
            Else
                .MoveNext
            End If
        Loop
    End With
    If Not b Then Me.cmbReportTrigger = ""
End Sub
Private Sub SetCmbTrigger()
    Dim b       As Boolean
    On Error Resume Next
    b = False

    With triggerRS
        .MoveFirst
        Do Until .EOF Or b
            If Me.cmbReportTrigger = ![trigger_desc] Then
                b = True
                Me.txtTriggerID = ![trigger_id]
            Else
                .MoveNext
            End If
        Loop
    End With
End Sub
Private Sub ShowGridFromButton(strKey As String)
    Dim i   As Long
    Dim c   As String
    
    i = -1
    c = "All Objects"
    Select Case strKey
        Case "menudefs"
            i = 0
            c = "Menu Definitions"
        Case "menus"
            i = 1
            c = "Menus"
        Case "menutopics"
            i = 2
            c = "Menu Topics"
        Case "form"
            i = 3
            c = "Forms"
        Case "report"
            i = 4
            c = "Reports"
        Case "application"
            i = 5
            c = "Modules or Applications"
    End Select
    Me.Caption = cCaptionTxt & " - " & c
    bclickIDX = i
    SetDataGrid
End Sub
Private Sub SetDataGrid()

    Dim objRS       As ADODB.Recordset
    Dim rsSQL       As String
    Dim osp         As VB6MousePointer
    
    osp = GetMousePointer
    
    On Error GoTo SDG_ERR
    
    rsSQL = "select obj_id, ObjectType, Disabled, " & _
        "obj_name As ObjectName, " & _
        "obj_default_desc as DefaultDesc, " & _
        "obj_comment as Comment " & _
        "from vw_secObjectView"
        
    If bclickIDX > -1 Then
        rsSQL = rsSQL & " where obj_type=" & bclickIDX
    End If
    If viewOrder = 0 Then
        rsSQL = rsSQL & " order by obj_name"
    Else
        rsSQL = rsSQL & " order by obj_default_desc"
    End If
    Set objRS = New ADODB.Recordset
    objRS.Open rsSQL, gDB, adOpenStatic, adLockReadOnly
    Set Me.grdObj.DataSource = objRS
    
    SetColWidths
    ClearObjFields
    
SDG_END:
    On Error Resume Next
    SetMousePointer osp
    Exit Sub
SDG_ERR:
    Ehandler Err.Number, Err.Description
    GoTo SDG_END
End Sub
Private Sub SetCommandButtons()
    Dim i   As Integer
    On Error Resume Next
    For i = 1 To Me.bBar.Buttons.count
        Me.bBar.Buttons(i).Image = _
            Me.ImageList1.ListImages(Me.bBar.Buttons(i).Key).Index
    Next i
End Sub
Private Sub SetImageCombo()
    Dim i       As Integer
    Dim k       As String
    
    With Me.ImageList1
        For i = 1 To .ListImages.count
            k = "K" & CStr(i)
            Me.icmbImage.ComboItems.Add , k, CStr(i), i, i
            Me.icmbSelImage.ComboItems.Add , k, CStr(i), i, i
        Next i
    End With
End Sub
Private Sub SetColWidths()
    On Error Resume Next
    With Me.grdObj
        If .Columns.count = 6 Then
            .Columns(0).width = 0
            If bclickIDX = -1 Then
                .Columns(1).width = 1200
            Else
                .Columns(1).width = 0
            End If
            .Columns(2).width = 900
            .Columns(2).NumberFormat = "Yes/No"
            .Columns(3).width = 1800
            .Columns(4).width = 2400
            .Columns(5).width = 3600
        End If
    End With
End Sub
Private Sub Form_Resize()
    On Error Resume Next
    With Me.grdObj
        .width = Me.ScaleWidth
        .Left = Me.ScaleLeft
        .Top = Me.pBox(0).height + 50
        .height = Me.ScaleHeight - (Me.pBox(1).height + 150 + _
                            Me.pBox(0).height + Me.pBox(0).Top)
    End With
    SetColWidths
End Sub
Private Sub LoadImageList()

    Dim pIdx        As Integer
    Dim i           As Integer
    Dim j           As Integer
    Dim li          As ListImage
    
    On Error GoTo LIL_ERR
    
    pIdx = 1
    For Each li In mdiOdyssey.gImageList.ListImages
        Me.ImageList1.ListImages.Add pIdx, li.Key, li.Picture
        pIdx = pIdx + 1
    Next
    
LIL_END:
    Exit Sub
LIL_ERR:
    MsgBox Err.Description, vbInformation, "Error: " & Err.Number
    GoTo LIL_END
End Sub
Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    Set depRS = Nothing
    Set objRS = Nothing
End Sub
Private Sub grdObj_Click()
    Dim i   As Long
    i = CLng(Me.grdObj.Columns(0).Value)
    ShowObjItem i
End Sub
Private Sub ShowObjItem(lngID As Long)

    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    Dim osp         As VB6MousePointer
    
    osp = GetMousePointer
    rsOpen = False
    
    On Error GoTo SOI_ERR
    
    ClearObjFields
    SetNewOldLabel 0
    rsSQL = "select * from secObjects " & _
        "where obj_id=" & lngID
    Set rs = New ADODB.Recordset
    SetMousePointer vb6Hourglass
    rs.Open rsSQL, gDB, adOpenForwardOnly, adLockReadOnly
    With rs
        If Not .EOF Then
            Me.txtComment = NullToS(![obj_comment])
            Me.txtDefDesc = NullToS(![obj_default_desc])
            Me.txtID = ![obj_id]
            Me.txtObjName = NullToS(![obj_name])
            Me.txtRptSubDir = NullToS(![obj_report_subdir])
            Me.txtObjType = intNullToZero(![obj_type])
            If Me.txtObjType > -1 And _
                Me.txtObjType < Me.cmbObjType.ListCount Then
                Me.cmbObjType.ListIndex = Me.txtObjType
            End If
            Me.txtDepID = intNullToZero(![obj_depends_id])
            Me.cmbInDB.ListIndex = ![server_mode_id]
            If ![disabled] Then
                Me.chkDisabled = 1
            Else
                Me.chkDisabled = 0
            End If
            If ![obj_multi] Then
                Me.chkMulti = 1
            Else
                Me.chkMulti = 0
            End If
            If ![restricted] Then
                Me.chkRestrict = 1
            Else
                Me.chkRestrict = 0
            End If
            If ![developer] Then
                Me.chkDeveloper = 1
            Else
                Me.chkDeveloper = 0
            End If
            Me.txtSortOrder = intNullToZero(![obj_sort_order])
            SetDependsCombo
            SetNewOldLabel 1
            Me.txtTriggerID = intNullToZero(![trigger_id])
            SetTrigger
            On Error Resume Next
            Me.icmbImage.SelectedItem = _
                Me.icmbImage.ComboItems("K" & CStr(intNullToZero(![obj_image])))
            Me.icmbSelImage.SelectedItem = _
                Me.icmbSelImage.ComboItems("K" & CStr(intNullToZero(![obj_selectedimage])))
        End If
    End With
    
SOI_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
SOI_ERR:
    Ehandler Err.Number, Err.Description
    GoTo SOI_END
End Sub
Private Sub ClearObjFields()
    
    Dim i   As Integer
    
    Me.txtComment = ""
    Me.txtDefDesc = ""
    Me.txtID = ""
    Me.txtObjName = ""
    Me.txtRptSubDir = ""
    Me.chkDisabled = 0
    Me.chkMulti = 0
    Me.chkRestrict = 0
    Me.chkDeveloper = 0
    Me.txtSortOrder = 0
    i = 1
    If bclickIDX > 0 And bclickIDX < Me.cmbObjType.ListCount Then
        i = bclickIDX
    End If
    Me.txtObjType = i
    Me.cmbObjType.ListIndex = i
    Me.txtDepID = 0
    Me.cmbDepObj.ListIndex = 0
    Me.txtTriggerID = 0
    Me.cmbReportTrigger.ListIndex = 0
    Me.cmbInDB.ListIndex = 0
    
End Sub
Private Sub objRS_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
    On Error Resume Next
    ClearObjFields
    With objRS
        If Not (.BOF Or .EOF) Then
            ShowObjItem CLng(![obj_id])
        End If
    End With
End Sub
Private Sub SetNewOldLabel(lTyp As Long)
    Me.lblNewOld.Caption = ""
    Select Case lTyp
        Case 1
            Me.lblNewOld.Caption = "Existing"
            Me.lblNewOld.ForeColor = 8388608
        Case 2
            Me.lblNewOld.Caption = "New"
            Me.lblNewOld.ForeColor = 16384
    End Select
End Sub
Private Sub LoadDepRS(Optional optForceReset As Boolean)

    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    Dim f           As ADODB.Field
    
    Dim refreshOn   As Boolean
    
    Dim nr          As Long
    Dim x           As String
    Dim osp         As VB6MousePointer
    
    osp = GetMousePointer
    rsOpen = False
    Me.cmbDepObj.clear
    Me.cmbDepObj.AddItem "No dependency."
    Me.cmbDepObj.ListIndex = 0
    refreshOn = False
    If Not IsMissing(optForceReset) Then
        refreshOn = optForceReset
    End If
    If depRSRecs < 1 Then refreshOn = True
    
    On Error GoTo LDR_ERR
    
    If Not refreshOn Then GoTo LDR_LOADTABLE
    
    depRSRecs = 0
    rsSQL = "select obj_id, obj_type, " & _
        "ObjectType, disabled, " & _
        "obj_name, obj_default_desc " & _
        "from vw_secObjectView"
        
    rsSQL = rsSQL & " order by "
    Select Case dClickIdx
        Case 0
            rsSQL = rsSQL & "obj_type, obj_default_desc"
        Case 1
            rsSQL = rsSQL & "obj_default_desc, obj_type"
    End Select
    
    Set rs = New ADODB.Recordset
    Set depRS = New ADODB.Recordset
    
    rs.Open rsSQL, gDB, adOpenForwardOnly, adLockReadOnly
    With rs
        For Each f In .Fields
            depRS.Fields.Append f.Name, f.Type, f.DefinedSize, adFldMayBeNull
        Next
        depRS.Open
        Do Until .EOF
            depRS.AddNew
            For Each f In .Fields
                depRS.Fields(f.Name).Value = f.Value
            Next
            depRS.Update
            depRSRecs = depRSRecs + 1
            .MoveNext
        Loop
        rs.Close
        rsOpen = False
    End With
    
LDR_LOADTABLE:
    If depRSRecs > 0 Then
        With depRS
            .MoveFirst
            Do Until .EOF
                Select Case dClickIdx
                    Case 1
                        x = NullToS(![obj_default_desc]) & _
                            ", " & ![ObjectType] & " (" & _
                            NullToS(![obj_name]) & ")"
                    Case 0
                        x = NullToS(![ObjectType]) & _
                            ", " & ![obj_default_desc] & " (" & _
                            NullToS(![obj_name]) & ")"
                End Select
                Me.cmbDepObj.AddItem x
                .MoveNext
            Loop
            Me.cmbDepObj.ListIndex = 0
        End With
    End If
    
    SetDependsCombo
    
LDR_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LDR_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LDR_END
End Sub
Private Sub SetDependsCombo()
    
    Dim dID         As Long
    Dim i           As Long
    Dim w           As String
    Dim f           As Boolean
    
    On Error GoTo SDC_END
    
    If depRSRecs < 1 Then
        dClickIdx = 0
        LoadDepRS True
    End If
    
    dID = intNullToZero(Me.txtDepID)
    Me.cmbDepObj.ListIndex = 0
    If dID < 1 Then GoTo SDC_END
    
    With depRS
        .MoveFirst
        If 1 = 1 Then
        w = "obj_id=" & dID
        .Find w
        If Not (.BOF Or .EOF) Then
            Me.cmbDepObj.ListIndex = .AbsolutePosition
        End If
        
        Else
        
        f = False
        Do Until f Or .EOF
            If dID = ![obj_id] Then
                Me.cmbDepObj.ListIndex = .AbsolutePosition
                f = True
            Else
                .MoveNext
            End If
        Loop
        
        End If
        
    End With
    
SDC_END:
    Exit Sub
End Sub
Private Sub SettxtDepID()

    Dim dID             As Long
    Dim dIdx            As Long
    
    dID = 0
    On Error GoTo ST_END
    dIdx = Me.cmbDepObj.ListIndex
    If dIdx = 0 Then GoTo ST_END
    dIdx = dIdx - 1
    With depRS
        .MoveFirst
        .Move dIdx
        dID = ![obj_id]
    End With
ST_END:
    On Error Resume Next
    Me.txtDepID = dID
    Exit Sub
End Sub
Private Sub txtDefDesc_DblClick()
    Me.txtDefDesc = Me.txtObjName
End Sub
Private Sub SetVisControls(Index As Long)

    On Error Resume Next
    
    Me.lblImage.enabled = False
    Me.lblObjID.enabled = False
    Me.lblSelImage.enabled = False
    Me.lblDepends.enabled = False
    
    Me.cmdShowDep(0).enabled = False
    Me.cmdShowDep(1).enabled = False
    Me.txtID.enabled = False
    Me.cmbDepObj.enabled = False
    Me.icmbImage.enabled = False
    Me.icmbSelImage.enabled = False
    
    Me.cmbReportTrigger.enabled = False
    Me.lblTrigger.enabled = False
    Me.lblRptSubDir.enabled = False
    Me.txtRptSubDir.enabled = False
    
    Me.chkMulti.Visible = False
    Me.chkRestrict.Visible = False
    Me.lblSortOrder.Visible = False
    Me.txtSortOrder.Visible = False
    
    If Index > 0 Then
        Me.lblImage.enabled = True
        Me.lblSelImage.enabled = True
        Me.icmbImage.enabled = True
        Me.icmbSelImage.enabled = True
        If Index > 1 Then
            Me.lblDepends.enabled = True
            Me.cmdShowDep(0).enabled = True
            Me.cmdShowDep(1).enabled = True
            Me.txtID.enabled = True
            Me.cmbDepObj.enabled = True
        End If
    End If
    
    Select Case Index
        Case 0
            Me.lblSortOrder.Visible = True
            Me.txtSortOrder.Visible = True
        Case 3
            Me.chkMulti.Visible = True
            Me.chkRestrict.Visible = True
        Case 4
            Me.lblTrigger.enabled = True
            Me.cmbReportTrigger.enabled = True
            Me.lblRptSubDir.enabled = True
            Me.txtRptSubDir.enabled = True
    End Select
    
End Sub
