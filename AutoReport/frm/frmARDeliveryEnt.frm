VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmARDeliveryEnt 
   Caption         =   "Multiple Delivery Points"
   ClientHeight    =   5310
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7725
   Icon            =   "frmARDeliveryEnt.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   5310
   ScaleWidth      =   7725
   Begin VB.Frame frameItemEdit 
      Caption         =   "ItemEdit"
      Height          =   1455
      Left            =   120
      TabIndex        =   26
      Top             =   3120
      Width           =   7455
      Begin VB.CheckBox chkItemInactive 
         Alignment       =   1  'Right Justify
         Caption         =   "Inactive?"
         Height          =   255
         Left            =   6000
         TabIndex        =   13
         Top             =   240
         Width           =   1215
      End
      Begin VB.TextBox txtDviID 
         BackColor       =   &H0000FFFF&
         Height          =   285
         Left            =   1320
         TabIndex        =   38
         TabStop         =   0   'False
         Top             =   120
         Visible         =   0   'False
         Width           =   150
      End
      Begin VB.TextBox txtDest 
         Height          =   285
         Index           =   2
         Left            =   3000
         TabIndex        =   12
         Text            =   "jd2"
         Top             =   480
         Width           =   1575
      End
      Begin VB.TextBox txtDest 
         Height          =   285
         Index           =   1
         Left            =   1680
         TabIndex        =   11
         Text            =   "jd1"
         Top             =   480
         Width           =   1575
      End
      Begin VB.TextBox txtCopies 
         Height          =   285
         Left            =   6600
         MaxLength       =   2
         TabIndex        =   14
         Top             =   600
         Width           =   495
      End
      Begin VB.CommandButton cmdBrowseDest 
         Height          =   375
         Index           =   0
         Left            =   5400
         Picture         =   "frmARDeliveryEnt.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   10
         ToolTipText     =   "Show Printers"
         Top             =   495
         Width           =   375
      End
      Begin VB.TextBox txtDest 
         Height          =   285
         Index           =   0
         Left            =   1320
         TabIndex        =   8
         Text            =   "jd0"
         Top             =   600
         Width           =   3975
      End
      Begin VB.ComboBox cmbJobDestType 
         Height          =   315
         Left            =   1320
         TabIndex        =   7
         Top             =   240
         Width           =   1335
      End
      Begin VB.TextBox txtSubject 
         Height          =   285
         Left            =   1320
         TabIndex        =   9
         Top             =   960
         Width           =   6015
      End
      Begin MSComCtl2.UpDown upDownCopies 
         Height          =   255
         Left            =   7080
         TabIndex        =   15
         Top             =   600
         Width           =   195
         _ExtentX        =   344
         _ExtentY        =   450
         _Version        =   393216
         Value           =   1
         Max             =   99
         Enabled         =   -1  'True
      End
      Begin VB.Label lblSubject 
         Caption         =   "Subject"
         Height          =   255
         Left            =   120
         TabIndex        =   30
         Top             =   960
         Width           =   1095
      End
      Begin VB.Label lblCopies 
         Caption         =   "Copies"
         Height          =   255
         Left            =   5880
         TabIndex        =   29
         Top             =   600
         Width           =   615
      End
      Begin VB.Label lblDestination 
         Caption         =   "Destination"
         Height          =   255
         Left            =   120
         TabIndex        =   28
         Top             =   600
         Width           =   1095
      End
      Begin VB.Label lblLabels 
         Caption         =   "Output to"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   27
         Top             =   240
         Width           =   855
      End
   End
   Begin MSDataGridLib.DataGrid grdItems 
      Height          =   2175
      Left            =   120
      TabIndex        =   6
      Top             =   2400
      Width           =   7335
      _ExtentX        =   12938
      _ExtentY        =   3836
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
   Begin VB.Frame frameDPEdit 
      Caption         =   "DPedit"
      Height          =   1095
      Left            =   120
      TabIndex        =   35
      Top             =   1200
      Width           =   7455
      Begin VB.CommandButton cmdSaveHdr 
         Caption         =   "Save"
         Height          =   300
         Left            =   6240
         TabIndex        =   5
         Top             =   600
         Width           =   855
      End
      Begin VB.CommandButton cmdAddHdr 
         Caption         =   "Add"
         Height          =   300
         Left            =   6240
         TabIndex        =   4
         Top             =   240
         Width           =   855
      End
      Begin VB.CheckBox chkDefunct 
         Alignment       =   1  'Right Justify
         Caption         =   "Obsolete?"
         Height          =   255
         Left            =   4200
         TabIndex        =   3
         Top             =   240
         Width           =   1095
      End
      Begin VB.TextBox txtID 
         Height          =   285
         Left            =   1440
         Locked          =   -1  'True
         TabIndex        =   1
         Top             =   240
         Width           =   615
      End
      Begin VB.TextBox txtDesc 
         Height          =   285
         Left            =   1440
         TabIndex        =   2
         Top             =   600
         Width           =   3735
      End
      Begin VB.Label lblDelivery 
         Caption         =   "Delivery Point"
         Height          =   255
         Left            =   120
         TabIndex        =   37
         Top             =   600
         Width           =   1095
      End
      Begin VB.Label Label1 
         Caption         =   "ID"
         Height          =   255
         Left            =   120
         TabIndex        =   36
         Top             =   240
         Width           =   375
      End
   End
   Begin VB.ListBox lstDeliv 
      Columns         =   3
      ForeColor       =   &H00800000&
      Height          =   1035
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   7455
   End
   Begin VB.PictureBox picButtons 
      Align           =   2  'Align Bottom
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   300
      Left            =   0
      ScaleHeight     =   300
      ScaleWidth      =   7725
      TabIndex        =   32
      Top             =   4710
      Width           =   7725
      Begin VB.CommandButton cmdAdd 
         Caption         =   "&Add"
         Height          =   300
         Left            =   59
         TabIndex        =   16
         Top             =   0
         Width           =   1095
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "&Edit"
         Height          =   300
         Left            =   1213
         TabIndex        =   17
         Top             =   0
         Width           =   1095
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "&Delete"
         Height          =   300
         Left            =   2367
         TabIndex        =   18
         Top             =   0
         Width           =   1095
      End
      Begin VB.CommandButton cmdRefresh 
         Caption         =   "&Refresh"
         Height          =   300
         Left            =   3521
         TabIndex        =   19
         Top             =   0
         Width           =   1095
      End
      Begin VB.CommandButton cmdClose 
         Caption         =   "&Close"
         Height          =   300
         Left            =   4675
         TabIndex        =   20
         Top             =   0
         Width           =   1095
      End
      Begin VB.CommandButton cmdUpdate 
         Caption         =   "&Update"
         Height          =   300
         Left            =   59
         TabIndex        =   34
         Top             =   0
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "&Cancel"
         Height          =   300
         Left            =   1213
         TabIndex        =   33
         Top             =   0
         Visible         =   0   'False
         Width           =   1095
      End
   End
   Begin VB.PictureBox picStatBox 
      Align           =   2  'Align Bottom
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   300
      Left            =   0
      ScaleHeight     =   300
      ScaleWidth      =   7725
      TabIndex        =   31
      Top             =   5010
      Width           =   7725
      Begin VB.CommandButton cmdFirst 
         Height          =   300
         Left            =   0
         Picture         =   "frmARDeliveryEnt.frx":0544
         Style           =   1  'Graphical
         TabIndex        =   21
         Top             =   0
         UseMaskColor    =   -1  'True
         Width           =   345
      End
      Begin VB.CommandButton cmdPrevious 
         Height          =   300
         Left            =   345
         Picture         =   "frmARDeliveryEnt.frx":0886
         Style           =   1  'Graphical
         TabIndex        =   22
         Top             =   0
         UseMaskColor    =   -1  'True
         Width           =   345
      End
      Begin VB.CommandButton cmdNext 
         Height          =   300
         Left            =   4200
         Picture         =   "frmARDeliveryEnt.frx":0BC8
         Style           =   1  'Graphical
         TabIndex        =   24
         Top             =   0
         UseMaskColor    =   -1  'True
         Width           =   345
      End
      Begin VB.CommandButton cmdLast 
         Height          =   300
         Left            =   4545
         Picture         =   "frmARDeliveryEnt.frx":0F0A
         Style           =   1  'Graphical
         TabIndex        =   25
         Top             =   0
         UseMaskColor    =   -1  'True
         Width           =   345
      End
      Begin VB.Label lblStatus 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   690
         TabIndex        =   23
         Top             =   0
         Width           =   3360
      End
   End
End
Attribute VB_Name = "frmARDeliveryEnt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim WithEvents dvRS     As ADODB.Recordset
Attribute dvRS.VB_VarHelpID = -1
Dim WithEvents dviRS    As ADODB.Recordset
Attribute dviRS.VB_VarHelpID = -1


'===============================================================

Private Sub cmbJobDestType_Click()
    SetEditFields CLng(Me.cmbJobDestType.ListIndex)
End Sub
Private Sub cmdAddHdr_Click()
    Me.txtID = ""
    Me.txtDesc = ""
    Me.chkDefunct = 0
    Me.txtDesc.SetFocus
End Sub
Private Sub cmdBrowseDest_Click(Index As Integer)
    SetPrinter
End Sub
Private Sub cmdSaveHdr_Click()
    SaveDpHdr
End Sub
Private Sub SaveDpHdr()

    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    
    Dim dvID        As Long
    Dim i           As Integer
    Dim j           As Long
    Dim k           As Long
    Dim X           As String
    Dim b           As Boolean
    
    Dim osp         As VB6MousePointer
    
    On Error GoTo SDH_ERR
    osp = GetMousePointer
    rsOpen = False
    
    rsSQL = "select * from auto_report_delivery where ardeliv_id="
    If intNullToZero(Me.txtID) = 0 Then
        dvID = -1
    Else
        dvID = Me.txtID
    End If
    rsSQL = rsSQL & dvID
    Set rs = New ADODB.Recordset
    SetMousePointer vb6Hourglass
    rs.Open rsSQL, gJSDB, adOpenDynamic, adLockOptimistic
    rsOpen = True
    
    With rs
        If dvID < 0 Then
            .AddNew
        End If
        ![ardeliv_desc] = Me.txtDesc
        If Me.chkDefunct = 0 Then
            ![ardeliv_obsolete] = False
        Else
            ![ardeliv_obsolete] = True
        End If
        .Update
        Me.txtID = ![ardeliv_id]
        .Close
        rsOpen = False
    End With
    
    dvID = Me.txtID
    LoadDeliveryPoints
    b = False
    i = 0
    With Me.lstDeliv
        Do Until b Or (i > .ListCount - 1)
            X = .List(i)
            j = InStr(1, X, " - ") - 1
            k = CLng(Left$(X, j))
            If k = dvID Then
                b = True
                .ListIndex = i
            Else
                i = i + 1
            End If
        Loop
    End With
    
SDH_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
SDH_ERR:
    Ehandler Err.Number, Err.Description
    GoTo SDH_END
End Sub
Private Sub SaveDPItem(dvID As Long)

    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    
    Dim dviID       As Long
    Dim i           As Integer
    Dim j           As Long
    Dim k           As Long
    Dim X           As String
    Dim b           As Boolean
    
    Dim osp         As VB6MousePointer
    
    On Error GoTo SDI_ERR
    osp = GetMousePointer
    rsOpen = False
    
    rsSQL = "select * from auto_report_delivery_items where ardelivi_id="
    If intNullToZero(Me.txtDviID) = 0 Then
        dviID = -1
    Else
        dviID = Me.txtDviID
    End If
    rsSQL = rsSQL & dviID
    Set rs = New ADODB.Recordset
    SetMousePointer vb6Hourglass
    rs.Open rsSQL, gJSDB, adOpenDynamic, adLockOptimistic
    rsOpen = True
    
    With rs
        If dviID < 1 Then
            .AddNew
        End If
        ![ardeliv_id] = dvID
        ![ardelivi_print_copies] = intNullToZero(Me.txtCopies)
        ![ardelivi_dest_printer] = NullToS(Me.txtDest(0))
        ![ardelivi_dest_fax] = NullToS(Me.txtDest(1))
        ![ardelivi_dest_email] = NullToS(Me.txtDest(2))
        ![ardelivi_dest_subject] = NullToS(Me.txtSubject)
        ![ardelivi_dest_type] = Me.cmbJobDestType.ListIndex
        If Me.chkItemInactive = 0 Then
            ![ardelivi_inactive] = False
        Else
            ![ardelivi_inactive] = True
        End If
        .Update
        Me.txtDviID = ![ardelivi_id]
        .Close
        rsOpen = False
    End With
    
    dviID = Me.txtDviID
    SetItemGrid dvID
    On Error GoTo SDI_END
    With dviRS
        .MoveFirst
        b = False
        Do Until b Or .EOF
            If ![ardelivi_id] = dviID Then
                b = True
            Else
                .MoveNext
            End If
        Loop
    End With
    
SDI_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
SDI_ERR:
    Ehandler Err.Number, Err.Description
    GoTo SDI_END
End Sub
Private Sub dviRS_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
    On Error Resume Next
    Me.lblStatus.Caption = "Record: " & _
            CStr(dviRS.AbsolutePosition)
    SetEditFrame
End Sub
Private Sub ClearEditFields()
    Me.txtCopies = 1
    Me.upDownCopies.Value = 1
    Me.txtDest(0) = ""
    Me.txtDest(2) = ""
    Me.txtSubject = ""
    Me.txtDviID = ""
    Me.chkItemInactive = 0
    Me.cmbJobDestType.ListIndex = 0
    cmbJobDestType_Click
End Sub
Private Sub SetEditFrame()
    
    Dim i   As Long
    
    On Error GoTo SEF_ERR
    
    SetEditFields -1
    
    With dviRS
        If Not (.BOF And .EOF) Then
            On Error Resume Next
            i = 0
            i = intNullToZero(![ardelivi_print_copies])
            If i < 1 Then
                i = 1
            Else
                If i > 99 Then
                    i = 99
                End If
            End If
            
            On Error GoTo SEF_ERR
            
            Me.txtCopies = i
            Me.upDownCopies.Value = i
            Me.txtDviID = NullToS(![ardelivi_id])
            Me.txtDest(0) = NullToS(![ardelivi_dest_printer])
            Me.txtDest(1) = NullToS(![ardelivi_dest_fax])
            Me.txtDest(2) = NullToS(![ardelivi_dest_email])
            Me.txtSubject = NullToS(![ardelivi_dest_subject])
            If vb6IsNull(![ardelivi_inactive]) Then
                Me.chkItemInactive = 0
            Else
                If ![ardelivi_inactive] Then
                    Me.chkItemInactive = 1
                Else
                    Me.chkItemInactive = 0
                End If
            End If
            Me.cmbJobDestType.ListIndex = intNullToZero(![ardelivi_dest_type])
            cmbJobDestType_Click
        End If
    End With
    
    GoTo SEF_END
    
SEF_END:
    On Error Resume Next
    Exit Sub
SEF_ERR:
    Ehandler Err.Number, Err.Description
    GoTo SEF_END
End Sub
Private Sub Form_Load()
    
    Dim i       As Integer
    
    With Me.cmbJobDestType
        .clear
        .AddItem "Printer"
        .AddItem "Fax"
        .AddItem "E-Mail"
        .ListIndex = 0
        cmbJobDestType_Click
    End With
    
    For i = Me.txtDest.LBound To Me.txtDest.UBound
        Me.txtDest(i).Text = ""
    Next i
    Me.frameDPEdit.Caption = ""
    Me.frameItemEdit.Caption = ""
    SetEditFields 0
    EnableEditFrame False
    SetButtons True
    LoadDeliveryPoints
    
    
End Sub
Private Sub SetEditFields(fTyp As Long)

    Dim i       As Integer
    
    For i = Me.txtDest.LBound To Me.txtDest.UBound
        Me.txtDest(i).Visible = False
    Next i
    Me.txtCopies.Visible = False
    Me.lblCopies.Visible = False
    Me.cmdBrowseDest(0).Visible = False
    Me.txtSubject.enabled = False
    Me.lblSubject.enabled = False
    Me.upDownCopies.Visible = False
    
    Select Case fTyp
        Case 0
            Me.txtDest(0).Visible = True
            Me.lblDestination.Caption = "Printer"
            Me.cmdBrowseDest(0).Visible = True
            Me.txtCopies.Visible = True
            Me.lblCopies.Visible = True
            Me.upDownCopies.Visible = True
        Case 1
            Me.txtDest(1).Visible = True
            Me.lblDestination.Caption = "Fax Number"
            Me.lblSubject.enabled = True
            Me.txtSubject.enabled = True
        Case 2
            Me.txtDest(2).Visible = True
            Me.lblDestination.Caption = "E-mail Address"
            Me.lblSubject.enabled = True
            Me.txtSubject.enabled = True
    End Select
    
End Sub
Private Sub SetPrinter()
    gTempString = NullToS(Me.txtDest(0))
    frmARSelPrinter.Show vbModal
    Me.txtDest(0) = gTempString
End Sub
Private Sub Form_Resize()
    
    Dim i       As Integer
    Dim wh      As Long
    
    If Me.width < 7845 Then Me.width = 7845
    If Me.height < 5715 Then Me.height = 5715
    
'Rescale all items only fixed
'height is frameDPedit
    wh = Me.height - 1050 'Workable height
    Me.lstDeliv.height = wh * 0.4
    Me.frameDPEdit.Top = Me.lstDeliv.Top + Me.lstDeliv.height + 50
    
    With Me.grdItems
        .Top = Me.frameDPEdit.Top + Me.frameDPEdit.height + 50
        .height = wh - (50 + Me.frameDPEdit.Top + Me.frameDPEdit.height)
        Me.frameItemEdit.Top = .Top
        .width = Me.width - 300
        Me.lstDeliv.width = .width
    End With

    With Me.txtDest(0)
        For i = Me.txtDest.LBound + 1 To Me.txtDest.UBound
            Me.txtDest(i).Left = .Left
            Me.txtDest(i).height = .height
            Me.txtDest(i).Top = .Top
            Me.txtDest(i).width = .width
        Next i
    End With
    Me.lblStatus.width = Me.width - 1500
    Me.cmdNext.Left = lblStatus.width + 700
    Me.cmdLast.Left = cmdNext.Left + 340
    
    SetGridWidths
    
End Sub
Private Sub grdItems_DblClick()
    cmdEdit_Click
End Sub
Private Sub lstDeliv_Click()
    Dim dvID            As Long
    If Me.lstDeliv.ListIndex > -1 Then
        ShowDeliveryPoint CStr(Me.lstDeliv)
        dvID = intNullToZero(Me.txtID)
        SetItemGrid dvID
    End If
End Sub
Private Sub txtCopies_Change()
    Me.upDownCopies.Value = intNullToZero(Me.txtCopies)
End Sub
Private Sub txtCopies_KeyPress(KeyAscii As Integer)
    If KeyAscii <> 8 And KeyAscii <> 13 Then
        If KeyAscii < 48 Or KeyAscii > 57 Then
            KeyAscii = 0
        End If
    End If
End Sub

Private Sub upDownCopies_Change()
    Me.txtCopies = Me.upDownCopies.Value
End Sub
Private Sub SetItemGrid(dvID As Long)

    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    Dim f           As ADODB.Field
    Dim i           As Integer
    Dim w           As Long
    Dim osp         As VB6MousePointer
    
    On Error GoTo SIG_ERR
    osp = GetMousePointer
    Set dviRS = Nothing
    Set dviRS = New ADODB.Recordset
    rsSQL = "select * from vw_AR_ShowDeliveryItems " & _
        "where DelivID=" & dvID & " order by viewOrder"
    dviRS.Open rsSQL, gJSDB, adOpenDynamic, adLockReadOnly
    Set Me.grdItems.DataSource = dviRS
    SetGridWidths
SIG_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
SIG_ERR:
    Ehandler Err.Number, Err.Description
    GoTo SIG_END
End Sub





Private Sub cmdAdd_Click()
    On Error GoTo AddErr
    Me.lblStatus.Caption = "Add record"
    SetButtons False
    ClearEditFields
    EnableEditFrame True
Exit Sub
AddErr:
    Ehandler Err.Number, Err.Description
End Sub
Private Sub EnableEditFrame(bv As Boolean)
    Me.lstDeliv.enabled = Not bv
    Me.frameDPEdit.enabled = Not bv
    Me.frameItemEdit.Visible = bv
    Me.frameItemEdit.enabled = bv
    Me.grdItems.Visible = Not bv
End Sub
Private Sub cmdDelete_Click()
    Dim dviID       As Long
    Dim dvID        As Long
    Dim rsSQL       As String
    Dim i           As Long
    Dim osp         As VB6MousePointer
    
    On Error GoTo DeleteErr
    
    osp = GetMousePointer
    dviID = dviRS![itemid]
    rsSQL = "delete from auto_report_delivery_items " & _
        "where ardelivi_id=" & dviID
    gJSDB.Execute rsSQL, i
    dvID = Me.txtID
    SetItemGrid dvID
DeleteEnd:
    On Error Resume Next
    SetMousePointer osp
    Exit Sub
DeleteErr:
    Ehandler Err.Number, Err.Description
    GoTo DeleteEnd
End Sub
Private Sub cmdRefresh_Click()
    On Error GoTo RefreshErr
    dviRS.Requery
    SetGridWidths
    EnableEditFrame False
    Exit Sub
RefreshErr:
    Ehandler Err.Number, Err.Description
End Sub
Private Sub cmdEdit_Click()
    On Error GoTo EditErr
    Me.lblStatus.Caption = "Edit record"
    SetButtons False
    EnableEditFrame True
    Exit Sub
EditErr:
    Ehandler Err.Number, Err.Description
End Sub
Private Sub cmdCancel_Click()
    On Error Resume Next
    Me.lblStatus.Caption = "Record: " & _
            CStr(dviRS.AbsolutePosition)
    SetButtons True
    EnableEditFrame False
    EnableEditFrame False
End Sub
Private Sub cmdUpdate_Click()
    Dim dvID            As Long
    On Error GoTo UpdateErr
    dvID = Me.txtID
    SaveDPItem dvID
    SetButtons True
    EnableEditFrame False
    Exit Sub
UpdateErr:
    Ehandler Err.Number, Err.Description
End Sub
Private Sub cmdClose_Click()
    Unload Me
End Sub
Private Sub cmdFirst_Click()
    On Error GoTo GoFirstError
    dviRS.MoveFirst
    EnableEditFrame False
    Exit Sub
GoFirstError:
    Ehandler Err.Number, Err.Description
End Sub
Private Sub cmdLast_Click()
    On Error GoTo GoLastError
    dviRS.MoveLast
    EnableEditFrame False
    Exit Sub
GoLastError:
    Ehandler Err.Number, Err.Description
End Sub
Private Sub cmdNext_Click()
    On Error GoTo GoNextError
    EnableEditFrame False
    If Not dviRS.EOF Then dviRS.MoveNext
    If dviRS.EOF And dviRS.RecordCount > 0 Then
        Beep
        dviRS.MoveLast
    End If
    Exit Sub
GoNextError:
    Ehandler Err.Number, Err.Description
End Sub
Private Sub cmdPrevious_Click()
    On Error GoTo GoPrevError
    EnableEditFrame False
    If Not dviRS.BOF Then dviRS.MovePrevious
    If dviRS.BOF And dviRS.RecordCount > 0 Then
        Beep
        dviRS.MoveFirst
    End If
    Exit Sub
GoPrevError:
    Ehandler Err.Number, Err.Description
End Sub
Private Sub SetButtons(bVal As Boolean)
    Me.cmdAdd.Visible = bVal
    Me.cmdEdit.Visible = bVal
    Me.cmdUpdate.Visible = Not bVal
    Me.cmdCancel.Visible = Not bVal
    Me.cmdDelete.Visible = bVal
    Me.cmdClose.Visible = bVal
    Me.cmdRefresh.Visible = bVal
    Me.cmdNext.enabled = bVal
    Me.cmdFirst.enabled = bVal
    Me.cmdLast.enabled = bVal
    Me.cmdPrevious.enabled = bVal
End Sub
Private Sub LoadDeliveryPoints()

    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    Dim f           As ADODB.Field
    Dim X           As String
    Dim osp         As VB6MousePointer
    
    On Error GoTo LDP_ERR
    rsOpen = False
    osp = GetMousePointer
    Set rs = Nothing
    Set rs = New ADODB.Recordset
    Me.lstDeliv.clear
    rsSQL = "select * from auto_report_delivery " & _
        "order by ardeliv_desc"
    
    rs.Open rsSQL, gJSDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs
        Do Until .EOF
            X = ""
            X = ![ardeliv_id] & " - "
            If Not vb6IsNull(![ardeliv_obsolete]) Then
                If ![ardeliv_obsolete] Then
                    X = X & "*"
                End If
            End If
            X = X & NullToS(![ardeliv_desc])
            Me.lstDeliv.AddItem X
            .MoveNext
        Loop
    End With
    
LDP_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LDP_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LDP_END
End Sub
Private Sub ShowDeliveryPoint(strDP As String)
    Dim i       As Long
    Dim X       As String
    i = InStr(strDP, " - ") - 1
    Me.txtID = Left$(strDP, i)

    If mId$(strDP, i + 4, 1) = "*" Then
        Me.chkDefunct = 1
        i = i + 4
    Else
        Me.chkDefunct = 0
        i = i + 3
    End If
    Me.txtDesc = Right$(strDP, Len(strDP) - i)
End Sub
Private Sub SetGridWidths()
    Dim i   As Integer
    Dim w   As Long
    With Me.grdItems
        If .Columns.count > 5 Then
            .Columns(0).width = 0
            .Columns(1).width = 0
            .Columns(2).width = 0
            .Columns(3).width = 700
            .Columns(4).width = 990
            w = 0
            For i = 0 To 4
                w = w + .Columns(i).width
            Next i
            w = .width - (w + 450)
            If w < 3050 Then w = 3050
            .Columns(5).width = w
            For i = 6 To .Columns.count - 1
                .Columns(i).width = 0
            Next i
        End If
    End With
End Sub
