VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomctl.ocx"
Begin VB.Form frmSecMenuTopics 
   Caption         =   "Menu Topics"
   ClientHeight    =   3240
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
   MDIChild        =   -1  'True
   ScaleHeight     =   3240
   ScaleWidth      =   6315
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   240
      Top             =   1200
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   393216
   End
   Begin VB.PictureBox picButtons 
      Align           =   2  'Align Bottom
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   540
      Left            =   0
      ScaleHeight     =   540
      ScaleWidth      =   6315
      TabIndex        =   6
      Top             =   2370
      Width           =   6315
      Begin VB.CommandButton cmdSwitch 
         Height          =   375
         Left            =   4680
         Picture         =   "frmSecMenuTopics.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   12
         ToolTipText     =   "Switch between single record and grid view"
         Top             =   90
         Width           =   375
      End
      Begin VB.CommandButton cmdClose 
         Caption         =   "&Close"
         Height          =   300
         Left            =   5160
         TabIndex        =   11
         Top             =   120
         Width           =   1095
      End
      Begin VB.CommandButton cmdRefresh 
         Caption         =   "&Refresh"
         Height          =   300
         Left            =   3521
         TabIndex        =   10
         Top             =   120
         Width           =   1095
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "&Delete"
         Height          =   300
         Left            =   2367
         TabIndex        =   9
         Top             =   120
         Width           =   1095
      End
      Begin VB.CommandButton cmdUpdate 
         Caption         =   "&Update"
         Height          =   300
         Left            =   1213
         TabIndex        =   8
         Top             =   120
         Width           =   1095
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "&Add"
         Height          =   300
         Left            =   59
         TabIndex        =   7
         Top             =   120
         Width           =   1095
      End
   End
   Begin VB.Frame frameFlds 
      BorderStyle     =   0  'None
      Height          =   2175
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   6735
      Begin VB.CheckBox chkDisabled 
         Caption         =   "Disabled?"
         DataField       =   "disabled"
         DataSource      =   "datPrimaryRS"
         Height          =   315
         Left            =   1680
         TabIndex        =   1
         Top             =   1440
         Width           =   1335
      End
      Begin VB.TextBox txtFields 
         DataField       =   "topic_id"
         DataSource      =   "datPrimaryRS"
         Height          =   285
         Index           =   0
         Left            =   1680
         Locked          =   -1  'True
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   120
         Width           =   975
      End
      Begin VB.TextBox txtFields 
         DataField       =   "topic_name"
         DataSource      =   "datPrimaryRS"
         Height          =   285
         Index           =   1
         Left            =   1680
         TabIndex        =   0
         Top             =   480
         Width           =   3855
      End
      Begin MSComctlLib.ImageCombo icmbImage 
         DataField       =   "topic_image"
         DataSource      =   "datPrimaryRS"
         Height          =   330
         Left            =   1680
         TabIndex        =   14
         Top             =   840
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   582
         _Version        =   393216
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         ImageList       =   "ImageList1"
      End
      Begin MSComctlLib.ImageCombo icmbSelImage 
         DataField       =   "topic_selectedimage"
         DataSource      =   "datPrimaryRS"
         Height          =   330
         Left            =   4560
         TabIndex        =   15
         Top             =   840
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   582
         _Version        =   393216
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         ImageList       =   "ImageList1"
      End
      Begin VB.Label lblLabels 
         Caption         =   "Menu Icon/Image"
         Height          =   255
         Index           =   6
         Left            =   120
         TabIndex        =   17
         Top             =   840
         Width           =   1455
      End
      Begin VB.Label lblLabels 
         Caption         =   "Selected Menu Icon/Image"
         Height          =   495
         Index           =   7
         Left            =   2880
         TabIndex        =   16
         Top             =   840
         Width           =   1335
      End
      Begin VB.Label lblLabels 
         Caption         =   "Topic ID"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   5
         Top             =   180
         Width           =   855
      End
      Begin VB.Label lblLabels 
         Caption         =   "Title"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   4
         Top             =   495
         Width           =   615
      End
   End
   Begin MSAdodcLib.Adodc datPrimaryRS 
      Align           =   2  'Align Bottom
      Height          =   330
      Left            =   0
      Top             =   2910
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
      Bindings        =   "frmSecMenuTopics.frx":014A
      Height          =   1965
      Left            =   0
      TabIndex        =   13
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
Attribute VB_Name = "frmSecMenuTopics"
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
Private Sub Form_Load()
    
    Dim rsSQL       As String
    
    Me.Width = cMinFrmWidth
    Me.Height = cMinFrmHeight
    rsSQL = "select topic_id,topic_name, " & _
            "topic_image, topic_selectedimage, " & _
            "disabled from secMenuTopics"
    On Error GoTo FL_ERR
    
    formDMode = 2
    SetFormDMode
    LoadImageList
    SetImageCombo
    
    With Me.datPrimaryRS
        .ConnectionString = db.ConnectionString
        .RecordSource = rsSQL
        .Refresh
    End With
    
FL_END:
    Exit Sub
FL_ERR:
    EHandlerADO Err.Number, Err.Description
End Sub
Private Sub Form_Resize()
    If Me.Width < cMinFrmWidth Then Me.Width = cMinFrmWidth
    If Me.Height < cMinFrmHeight Then Me.Height = cMinFrmHeight
    Me.grdDB.Height = Me.ScaleHeight _
                    - Me.datPrimaryRS.Height _
                    - 30 _
                    - Me.picButtons.Height
End Sub
Private Sub Form_Unload(Cancel As Integer)
    Screen.MousePointer = vbDefault
End Sub
Private Sub LoadImageList()

    Dim pIdx        As Integer
    Dim i           As Integer
    Dim j           As Integer
    Dim li          As ListImage
    
    On Error GoTo LIL_ERR
    
    pIdx = 1
    For Each li In mdiSecTest.gImageList.ListImages
        Me.ImageList1.ListImages.Add pIdx, li.Key, li.Picture
        pIdx = pIdx + 1
    Next
    
LIL_END:
    Exit Sub
LIL_ERR:
    MsgBox Err.Description, vbInformation, "Error: " & Err.Number
    GoTo LIL_END
End Sub
Private Sub SetImageCombo()
    Dim i       As Integer
    Dim k       As String
    
    With Me.ImageList1
        For i = 1 To .ListImages.Count
            k = "K" & CStr(i)
            Me.icmbImage.ComboItems.Add , k, CStr(i), i, i
            Me.icmbSelImage.ComboItems.Add , k, CStr(i), i, i
        Next i
    End With
End Sub
Private Sub datPrimaryRS_Error(ByVal ErrorNumber As Long, Description As String, ByVal Scode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, fCancelDisplay As Boolean)
    EHandlerADO Err.Number, Err.Description, _
        " Data Error (" & ErrorNumber & ") " & Description
End Sub
Private Sub datPrimaryRS_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
    Dim x       As String
    With Me.datPrimaryRS
        x = "Record: " & CStr(.Recordset.AbsolutePosition)
        If .Recordset.RecordCount > -1 Then
            x = x & " of " & .Recordset.RecordCount
        End If
        .Caption = x
        If Not (.Recordset.EOF Or .Recordset.BOF) Then
            On Error Resume Next
            Me.icmbImage.SelectedItem = _
                Me.icmbImage.ComboItems("K" & CStr(NullToZero(.Recordset.Fields("topic_image").Value)))
            Me.icmbSelImage.SelectedItem = _
                Me.icmbSelImage.ComboItems("K" & CStr(NullToZero(.Recordset.Fields("topic_selectedimage").Value)))
        End If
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
    EHandlerADO Err.Number, Err.Description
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
    EHandlerADO Err.Number, Err.Description
End Sub
Private Sub cmdRefresh_Click()
    On Error GoTo RefreshErr
    Me.datPrimaryRS.Refresh
    Exit Sub
RefreshErr:
    EHandlerADO Err.Number, Err.Description
End Sub
Private Sub cmdUpdate_Click()
    On Error GoTo UpdateErr
    Me.datPrimaryRS.Recordset.UpdateBatch adAffectAll
    Exit Sub
UpdateErr:
    EHandlerADO Err.Number, Err.Description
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
