VERSION 5.00
Begin VB.Form frmUsers 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "User Authorisations"
   ClientHeight    =   3795
   ClientLeft      =   1095
   ClientTop       =   360
   ClientWidth     =   6975
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   7.5
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmUsers.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3795
   ScaleWidth      =   6975
   Begin VB.CheckBox Res 
      DataField       =   "PrvRes"
      Height          =   285
      Left            =   3360
      TabIndex        =   29
      Top             =   2160
      Width           =   252
   End
   Begin VB.CheckBox Acct 
      DataField       =   "PrvActg"
      Height          =   285
      Left            =   3360
      TabIndex        =   27
      Top             =   1800
      Width           =   252
   End
   Begin VB.ListBox lstUsers 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   3570
      Left            =   4920
      TabIndex        =   26
      Top             =   0
      Width           =   1932
   End
   Begin VB.TextBox BookOffice 
      BackColor       =   &H0000FFFF&
      DataField       =   "BookOffice"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   1080
      TabIndex        =   25
      TabStop         =   0   'False
      Top             =   360
      Visible         =   0   'False
      Width           =   612
   End
   Begin VB.ComboBox cmbBookOffice 
      Height          =   300
      Left            =   1800
      TabIndex        =   5
      Top             =   2520
      Width           =   3012
   End
   Begin VB.CheckBox SysMgr 
      DataField       =   "PrvSysMgr"
      Height          =   285
      Left            =   3360
      TabIndex        =   3
      Top             =   1440
      Width           =   252
   End
   Begin VB.PictureBox picButtons 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   375
      Left            =   0
      ScaleHeight     =   375
      ScaleWidth      =   4890
      TabIndex        =   18
      Top             =   3000
      Width           =   4884
      Begin VB.CommandButton cmdCancel 
         Caption         =   "&Cancel"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   1200
         TabIndex        =   24
         Top             =   0
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.CommandButton cmdUpdate 
         Caption         =   "&Update"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   0
         TabIndex        =   23
         Top             =   0
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.CommandButton cmdClose 
         Caption         =   "&Close"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   3720
         TabIndex        =   22
         Top             =   0
         Width           =   1095
      End
      Begin VB.CommandButton cmdRefresh 
         Caption         =   "&Refresh"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   2400
         TabIndex        =   21
         Top             =   0
         Width           =   1095
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "&Edit"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   1200
         TabIndex        =   20
         Top             =   0
         Width           =   1095
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "&Add"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   0
         TabIndex        =   19
         Top             =   0
         Width           =   1095
      End
   End
   Begin VB.PictureBox picStatBox 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   300
      Left            =   0
      ScaleHeight     =   300
      ScaleWidth      =   4890
      TabIndex        =   12
      Top             =   3360
      Width           =   4884
      Begin VB.CommandButton cmdLast 
         Height          =   300
         Left            =   4440
         Style           =   1  'Graphical
         TabIndex        =   16
         Top             =   0
         UseMaskColor    =   -1  'True
         Width           =   345
      End
      Begin VB.CommandButton cmdNext 
         Height          =   300
         Left            =   4080
         Style           =   1  'Graphical
         TabIndex        =   15
         Top             =   0
         UseMaskColor    =   -1  'True
         Width           =   345
      End
      Begin VB.CommandButton cmdPrevious 
         Height          =   300
         Left            =   345
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   0
         UseMaskColor    =   -1  'True
         Width           =   345
      End
      Begin VB.CommandButton cmdFirst 
         Height          =   300
         Left            =   0
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   0
         UseMaskColor    =   -1  'True
         Width           =   345
      End
      Begin VB.Label lblStatus 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   720
         TabIndex        =   17
         Top             =   0
         Width           =   3360
      End
   End
   Begin VB.CheckBox UserEnabled 
      DataField       =   "UserEnabled"
      Height          =   285
      Left            =   3360
      TabIndex        =   4
      Top             =   1080
      Width           =   252
   End
   Begin VB.TextBox JobTitle 
      DataField       =   "JobTitle"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   1800
      TabIndex        =   2
      Top             =   700
      Width           =   3012
   End
   Begin VB.TextBox UserName 
      DataField       =   "UserName"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   1800
      TabIndex        =   1
      Top             =   380
      Width           =   3012
   End
   Begin VB.TextBox LogonName 
      DataField       =   "UserID"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   1800
      TabIndex        =   0
      Top             =   60
      Width           =   3012
   End
   Begin VB.Label lblLabels 
      Alignment       =   1  'Right Justify
      Caption         =   "Reservations"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   5
      Left            =   1440
      TabIndex        =   30
      Top             =   2160
      Width           =   1575
   End
   Begin VB.Label lblLabels 
      Alignment       =   1  'Right Justify
      Caption         =   "Accounts"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   4
      Left            =   1440
      TabIndex        =   28
      Top             =   1800
      Width           =   1575
   End
   Begin VB.Label lblLabels 
      Caption         =   "Booking Office"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   14
      Left            =   120
      TabIndex        =   11
      Top             =   2520
      Width           =   1335
   End
   Begin VB.Label lblLabels 
      Alignment       =   1  'Right Justify
      Caption         =   "User Enabled"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   13
      Left            =   1800
      TabIndex        =   10
      Top             =   1080
      Width           =   1215
   End
   Begin VB.Label lblLabels 
      Alignment       =   1  'Right Justify
      Caption         =   "System Manager"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   3
      Left            =   1440
      TabIndex        =   9
      Top             =   1440
      Width           =   1575
   End
   Begin VB.Label lblLabels 
      Caption         =   "Job Title"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   252
      Index           =   2
      Left            =   120
      TabIndex        =   8
      Top             =   696
      Width           =   1452
   End
   Begin VB.Label lblLabels 
      Caption         =   "User Name"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   252
      Index           =   1
      Left            =   120
      TabIndex        =   7
      Top             =   384
      Width           =   1452
   End
   Begin VB.Label lblLabels 
      Caption         =   "Logon Name"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   252
      Index           =   0
      Left            =   120
      TabIndex        =   6
      Top             =   60
      Width           =   1452
   End
End
Attribute VB_Name = "frmUsers"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim WithEvents adoPrimaryRS As ADODB.Recordset
Attribute adoPrimaryRS.VB_VarHelpID = -1
Dim mbChangedByCode As Boolean
Dim mvBookMark As Variant
Dim mbEditFlag As Boolean
Dim mbAddNewFlag As Boolean
Dim mbDataChanged As Boolean

Private Sub BookOffice_Change()
    SetBookOffice
End Sub
Private Sub cmbBookOffice_Click()
    SetCmbBookOffice
End Sub
Private Sub Form_Load()
    Dim x       As String
    Dim i       As Integer
    On Error GoTo FL_ERR
    x = "select UserID,UserName,JobTitle,UserEnabled,PrvSysMgr,PrvActg,PrvRes, BookOffice from [User Authorisations]"
    Set adoPrimaryRS = New ADODB.Recordset
    adoPrimaryRS.Open x, db, adOpenDynamic, adLockOptimistic
    Set Me.BookOffice.DataSource = adoPrimaryRS
    Set Me.UserEnabled.DataSource = adoPrimaryRS
    Set Me.LogonName.DataSource = adoPrimaryRS
    Set Me.JobTitle.DataSource = adoPrimaryRS
    Set Me.UserName.DataSource = adoPrimaryRS
    Set Me.SysMgr.DataSource = adoPrimaryRS
    With Me.cmbBookOffice
        .Clear
        For i = 1 To G_BookOffice.Count
            .AddItem G_BookOffice(i)
        Next i
    End With
    SetBookOffice
    UpdateUserList
    mbDataChanged = False
    Exit Sub
FL_ERR:
    DisplayErrorMessage
End Sub
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If mbEditFlag Or mbAddNewFlag Then Exit Sub
  Select Case KeyCode
    Case vbKeyEscape
      cmdClose_Click
    Case vbKeyEnd
      cmdLast_Click
    Case vbKeyHome
      cmdFirst_Click
    Case vbKeyUp, vbKeyPageUp
      If Shift = vbCtrlMask Then
        cmdFirst_Click
      Else
        cmdPrevious_Click
      End If
    Case vbKeyDown, vbKeyPageDown
      If Shift = vbCtrlMask Then
        cmdLast_Click
      Else
        cmdNext_Click
      End If
  End Select
End Sub
Private Sub Form_Unload(Cancel As Integer)
    Screen.MousePointer = vbDefault
End Sub
Private Sub adoPrimaryRS_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
    lblStatus.Caption = "Record: " & CStr(adoPrimaryRS.AbsolutePosition)
    SetBookOffice
End Sub
Private Sub adoPrimaryRS_WillChangeRecord(ByVal adReason As ADODB.EventReasonEnum, ByVal cRecords As Long, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
    Dim bCancel As Boolean
    Dim i       As Integer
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
    adoPrimaryRS.MoveLast
    adoPrimaryRS.AddNew
    Exit Sub
AddErr:
    DisplayErrorMessage
End Sub
Private Sub cmdRefresh_Click()
    Dim i       As Integer
    Dim j       As Integer
    On Error GoTo RefreshErr
    adoPrimaryRS.Requery
    Set Me.BookOffice.DataSource = adoPrimaryRS
    Set Me.UserEnabled.DataSource = adoPrimaryRS
    Set Me.LogonName.DataSource = adoPrimaryRS
    Set Me.JobTitle.DataSource = adoPrimaryRS
    Set Me.UserName.DataSource = adoPrimaryRS
    Set Me.SysMgr.DataSource = adoPrimaryRS
    Set Me.Acct.DataSource = adoPrimaryRS
    Set Me.Res.DataSource = adoPrimaryRS
    UpdateUserList
    Exit Sub
RefreshErr:
    DisplayErrorMessage
End Sub
Private Sub cmdEdit_Click()
    On Error GoTo EditErr
    lblStatus.Caption = "Edit record"
    mbEditFlag = True
    SetButtons False
    Exit Sub
EditErr:
    DisplayErrorMessage
End Sub
Private Sub cmdCancel_Click()
    On Error Resume Next
    SetButtons True
    mbEditFlag = False
    mbAddNewFlag = False
    adoPrimaryRS.CancelUpdate
    If mvBookMark > 0 Then
        adoPrimaryRS.Bookmark = mvBookMark
    Else
        adoPrimaryRS.MoveFirst
    End If
    mbDataChanged = False
End Sub
Private Sub cmdUpdate_Click()
    On Error GoTo UpdateErr
    adoPrimaryRS.UpdateBatch adAffectAll
    If mbAddNewFlag Then adoPrimaryRS.MoveLast
    mbEditFlag = False
    mbAddNewFlag = False
    SetButtons True
    mbDataChanged = False
    Exit Sub
UpdateErr:
    DisplayErrorMessage
End Sub
Private Sub cmdClose_Click()
    Unload Me
End Sub
Private Sub cmdFirst_Click()
    On Error GoTo GoFirstError
    adoPrimaryRS.MoveFirst
    mbDataChanged = False
    Exit Sub
GoFirstError:
    DisplayErrorMessage
End Sub
Private Sub cmdLast_Click()
    On Error GoTo GoLastError
    adoPrimaryRS.MoveLast
    mbDataChanged = False
    Exit Sub
GoLastError:
    DisplayErrorMessage
End Sub
Private Sub cmdNext_Click()
    On Error GoTo GoNextError
    If Not adoPrimaryRS.EOF Then adoPrimaryRS.MoveNext
    If adoPrimaryRS.EOF And adoPrimaryRS.RecordCount > 0 Then
        Beep
        adoPrimaryRS.MoveLast
    End If
    mbDataChanged = False
    Exit Sub
GoNextError:
    DisplayErrorMessage
End Sub
Private Sub cmdPrevious_Click()
    On Error GoTo GoPrevError
    If Not adoPrimaryRS.BOF Then adoPrimaryRS.MovePrevious
    If adoPrimaryRS.BOF And adoPrimaryRS.RecordCount > 0 Then
        Beep
        adoPrimaryRS.MoveFirst
    End If
    mbDataChanged = False
    Exit Sub
GoPrevError:
  DisplayErrorMessage
End Sub
Private Sub SetButtons(bVal As Boolean)
    cmdAdd.Visible = bVal
    cmdEdit.Visible = bVal
    cmdUpdate.Visible = Not bVal
    cmdCancel.Visible = Not bVal
    cmdClose.Visible = bVal
    cmdRefresh.Visible = bVal
    cmdNext.Enabled = bVal
    cmdFirst.Enabled = bVal
    cmdLast.Enabled = bVal
    cmdPrevious.Enabled = bVal
End Sub
Private Sub SetBookOffice()
    Dim i       As Integer
    i = BookOfficeArrIdx(Me.BookOffice)
    If i > 0 Then
        Me.cmbBookOffice = G_BookOffice(i)
    Else
        Me.cmbBookOffice = ""
    End If
End Sub
Private Sub SetCmbBookOffice()
    Dim i       As Integer
    Dim p       As Long
    Dim x       As String
    i = Me.cmbBookOffice.ListIndex + 1
    If i > 0 Then
        Me.BookOffice = StripOfficeKey(G_BookOffice(i))
    End If
End Sub
Private Sub UpdateUserList()
    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim osp         As Integer
    Dim x           As String
    
    On Error GoTo UUL_ERR
    rsOpen = False
    osp = Screen.MousePointer
        x = "select UserID from [User Authorisations] order by UserID"
    Set rs = New ADODB.Recordset
    rs.Open x, db, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    Me.lstUsers.Clear
    With rs
        Do Until .EOF
            Me.lstUsers.AddItem ![UserID]
            .MoveNext
        Loop
    End With
UUL_END:
    On Error Resume Next
    Screen.MousePointer = osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
UUL_ERR:
    DisplayErrorMessage Err.Description
    GoTo UUL_END
End Sub
Private Sub lstUsers_Click()
    Dim x       As String
    On Error GoTo LU_ERR
    If Me.lstUsers.ListIndex > -1 Then
        x = Me.lstUsers.List(Me.lstUsers.ListIndex)
        With adoPrimaryRS
            .MoveFirst
            x = DbleApostrophe(x)
            .Find "UserID='" & x & "'"
        End With
    End If
    Exit Sub
LU_ERR:
    DisplayErrorMessage Err.Description
End Sub

