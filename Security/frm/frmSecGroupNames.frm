VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form frmSecGroupNames 
   Caption         =   "Group Names"
   ClientHeight    =   2940
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6315
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   ScaleHeight     =   2940
   ScaleWidth      =   6315
   Begin VB.PictureBox picButtons 
      Align           =   2  'Align Bottom
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   540
      Left            =   0
      ScaleHeight     =   540
      ScaleWidth      =   6315
      TabIndex        =   7
      Top             =   2070
      Width           =   6315
      Begin VB.CommandButton cmdSwitch 
         Height          =   375
         Left            =   4680
         Picture         =   "frmSecGroupNames.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   13
         ToolTipText     =   "Switch between single record and grid view"
         Top             =   90
         Width           =   375
      End
      Begin VB.CommandButton cmdClose 
         Caption         =   "&Close"
         Height          =   300
         Left            =   5160
         TabIndex        =   12
         Top             =   120
         Width           =   1095
      End
      Begin VB.CommandButton cmdRefresh 
         Caption         =   "&Refresh"
         Height          =   300
         Left            =   3521
         TabIndex        =   11
         Top             =   120
         Width           =   1095
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "&Delete"
         Height          =   300
         Left            =   2367
         TabIndex        =   10
         Top             =   120
         Width           =   1095
      End
      Begin VB.CommandButton cmdUpdate 
         Caption         =   "&Update"
         Height          =   300
         Left            =   1213
         TabIndex        =   9
         Top             =   120
         Width           =   1095
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "&Add"
         Height          =   300
         Left            =   59
         TabIndex        =   8
         Top             =   120
         Width           =   1095
      End
   End
   Begin VB.Frame frameFlds 
      BorderStyle     =   0  'None
      Height          =   1575
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   6735
      Begin VB.CheckBox chkAdmin 
         Caption         =   "Administrator?"
         DataField       =   "group_admin"
         DataSource      =   "datPrimaryRS"
         Height          =   315
         Left            =   1680
         TabIndex        =   1
         Top             =   840
         Width           =   1575
      End
      Begin VB.CheckBox chkDisabled 
         Caption         =   "Disabled?"
         DataField       =   "disabled"
         DataSource      =   "datPrimaryRS"
         Height          =   315
         Left            =   1680
         TabIndex        =   2
         Top             =   1200
         Width           =   1455
      End
      Begin VB.TextBox txtFields 
         DataField       =   "group_id"
         DataSource      =   "datPrimaryRS"
         Height          =   285
         Index           =   0
         Left            =   1680
         Locked          =   -1  'True
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   120
         Width           =   975
      End
      Begin VB.TextBox txtFields 
         DataField       =   "group_name"
         DataSource      =   "datPrimaryRS"
         Height          =   285
         Index           =   1
         Left            =   1680
         TabIndex        =   0
         Top             =   480
         Width           =   3855
      End
      Begin VB.Label lblLabels 
         Caption         =   "Group ID"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   6
         Top             =   120
         Width           =   855
      End
      Begin VB.Label lblLabels 
         Caption         =   "Group Name"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   5
         Top             =   495
         Width           =   1215
      End
   End
   Begin MSAdodcLib.Adodc datPrimaryRS 
      Align           =   2  'Align Bottom
      Height          =   330
      Left            =   0
      Top             =   2610
      Width           =   6315
      _ExtentX        =   11139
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
      Bindings        =   "frmSecGroupNames.frx":014A
      Height          =   1965
      Left            =   0
      TabIndex        =   14
      Top             =   0
      Width           =   6315
      _ExtentX        =   11139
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
Attribute VB_Name = "frmSecGroupNames"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Dim formDMode           As Long
Const cMinFrmWidth      As Long = 6435
Const cMinFrmHeight     As Long = 3345

Private Sub cmdSwitch_Click()
    SetFormDMode
End Sub
Private Sub Form_Activate()
    If gDBIdx <> 0 Then
        MsgBox "You must be signed onto the LIVE database to run this option.", vbInformation, GetAppTitle
        Unload Me
    End If
End Sub
Private Sub Form_Load()
    Dim rsSQL       As String
    Me.width = cMinFrmWidth
    Me.height = cMinFrmHeight
    rsSQL = "select * from SecGroups order by group_name"
    
    On Error GoTo FL_ERR
    
    formDMode = 2
    SetFormDMode
    With Me.datPrimaryRS
        .ConnectionString = gDB.ConnectionString
        .RecordSource = rsSQL
        .Refresh
    End With
    
FL_END:
    Exit Sub
FL_ERR:
    Ehandler Err.Number, Err.Description
End Sub
Private Sub Form_Resize()
    If Me.width < cMinFrmWidth Then Me.width = cMinFrmWidth
    If Me.height < cMinFrmHeight Then Me.height = cMinFrmHeight
    Me.grdDB.height = Me.ScaleHeight _
                    - Me.datPrimaryRS.height _
                    - 30 _
                    - Me.picButtons.height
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
    With Me.datPrimaryRS
        x = "Record: " & CStr(.Recordset.AbsolutePosition)
        If .Recordset.RecordCount > -1 Then
            x = x & " of " & .Recordset.RecordCount
        End If
        .Caption = x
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
        Me.chkAdmin = 0
        Me.chkDisabled = 0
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
    Me.chkDisabled.Visible = False
    If formDMode = 2 Then
        For i = Me.txtFields.LBound To Me.txtFields.UBound
            Me.txtFields(i).Visible = True
            Me.lblLabels(i).Visible = True
        Next i
        Me.chkDisabled.Visible = True
        Me.frameFlds.Visible = True
        formDMode = 1
    Else
        Me.grdDB.Visible = True
        formDMode = 2
    End If
End Sub
Private Sub txtFields_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii <> 13 And KeyAscii <> 8 Then
        Select Case Index
            Case 2  'Numeric only
                If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
        End Select
    End If
End Sub
