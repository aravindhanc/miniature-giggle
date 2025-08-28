VERSION 5.00
Begin VB.Form frmDriversGuides 
   Caption         =   "Drivers and Guides"
   ClientHeight    =   4365
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6900
   Icon            =   "frmDriversGuides.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   4365
   ScaleWidth      =   6900
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame frameDets 
      Height          =   3735
      Left            =   2640
      TabIndex        =   3
      Top             =   480
      Width           =   4215
      Begin VB.CommandButton cmdSave 
         Caption         =   "Save"
         Height          =   375
         Left            =   2880
         TabIndex        =   16
         Top             =   3000
         Width           =   1095
      End
      Begin VB.CommandButton cmdDel 
         Caption         =   "Delete"
         Height          =   375
         Left            =   1560
         TabIndex        =   15
         Top             =   3000
         Width           =   1095
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "Add"
         Height          =   375
         Left            =   240
         TabIndex        =   14
         Top             =   3000
         Width           =   1095
      End
      Begin VB.ListBox lstType 
         ForeColor       =   &H00800000&
         Height          =   840
         Left            =   1440
         TabIndex        =   12
         Top             =   1920
         Width           =   2415
      End
      Begin VB.ComboBox cmbOffice 
         Height          =   315
         Index           =   1
         Left            =   1440
         TabIndex        =   10
         Top             =   1440
         Width           =   2415
      End
      Begin VB.TextBox txtLastName 
         Height          =   285
         Left            =   1440
         TabIndex        =   9
         Top             =   1080
         Width           =   2415
      End
      Begin VB.TextBox txtFirstName 
         Height          =   285
         Left            =   1440
         TabIndex        =   7
         Top             =   720
         Width           =   2415
      End
      Begin VB.TextBox txtID 
         Height          =   285
         Left            =   1440
         Locked          =   -1  'True
         TabIndex        =   5
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label Label1 
         Caption         =   "Type"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   13
         Top             =   1920
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Office"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   11
         Top             =   1440
         Width           =   975
      End
      Begin VB.Label Label2 
         Caption         =   "Last Name"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   8
         Top             =   1080
         Width           =   975
      End
      Begin VB.Label Label2 
         Caption         =   "First Name"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   6
         Top             =   720
         Width           =   975
      End
      Begin VB.Label Label2 
         Caption         =   "ID"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   4
         Top             =   240
         Width           =   375
      End
   End
   Begin VB.ListBox lstDG 
      ForeColor       =   &H00008000&
      Height          =   3570
      Left            =   120
      TabIndex        =   2
      Top             =   600
      Width           =   2535
   End
   Begin VB.ComboBox cmbOffice 
      Height          =   315
      Index           =   0
      Left            =   1800
      TabIndex        =   0
      Top             =   120
      Width           =   5055
   End
   Begin VB.Label Label1 
      Caption         =   "Office"
      Height          =   255
      Index           =   3
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   1455
   End
End
Attribute VB_Name = "frmDriversGuides"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmbOffice_Click(Index As Integer)
    If Index = 0 Then
        EnabFields False
        ClearEntryFields
        LoadDriversGuides
    End If
End Sub
Private Sub cmdAdd_Click()
    ClearEntryFields
    EnabFields True
    Me.cmdDel.enabled = False
    Me.txtFirstName.SetFocus
End Sub
Private Sub cmdDel_Click()
    
    Dim mResp   As Integer
    Dim txtSQL  As String
    
    mResp = MsgBox("Delete this record?", _
            vbYesNo + vbDefaultButton2 + vbQuestion, _
            GetAppTitle)
    If mResp = vbYes Then
        txtSQL = "delete from drivers_guides where dg_id=" & Me.txtID
        If ioATTEMPT(0, ioTRANSACTION, txtSQL) < 0 Then
            MsgBox "Delete action failed.", , GetAppTitle
        End If
    End If
    
    cmbOffice_Click 0
    
End Sub
Private Sub cmdSave_Click()
    Dim rs              As ADODB.Recordset
    Dim i               As Long
    Dim txtSQL          As String
    Dim smp             As VB6MousePointer
    
    On Error GoTo CS_ERR
    smp = GetMousePointer
    Set rs = New ADODB.Recordset
    If Me.txtID <> "" Then
        i = CLng(Me.txtID)
    Else
        i = -1
    End If
    txtSQL = "select * from drivers_guides " & _
        "where dg_id=" & i
    SetMousePointer vb6Hourglass
    
    rs.Open txtSQL, gDB, adOpenDynamic, adLockOptimistic
    If i = -1 Then rs.AddNew
    With rs
        .Fields("last_name") = Me.txtLastName
        .Fields("first_name") = Me.txtFirstName
        .Fields("office_id") = Me.cmbOffice(1).ItemData(Me.cmbOffice(1).ListIndex)
        .Fields("dg_type") = Me.lstType.ListIndex
        .Update
        Me.txtID = .Fields("dg_id")
    End With
    rs.Close
    
    cmbOffice_Click 0
    
CS_END:
    On Error Resume Next
    SetMousePointer smp
    Exit Sub
CS_ERR:
    Ehandler Err.Number, Err.Description
    GoTo CS_END
End Sub
Private Sub Form_Load()
    With Me.lstType
        .clear
        .AddItem "Driver and Guide"
        .AddItem "Driver"
        .AddItem "Guide"
    End With
    ClearEntryFields
    EnabFields False
    LoadOfficeCombo
End Sub
Private Sub LoadOfficeCombo()
    Dim txtSQL          As String
    txtSQL = "select office_id,rtrim(ltrim(office_name)) as office_name " & _
        "from office order by office_name"
    Me.cmbOffice(0).clear
    Me.cmbOffice(1).clear
    Call LoadBox(cmbOffice(0), txtSQL, -1)
    Call LoadBox(cmbOffice(1), txtSQL, -1)
End Sub
Private Sub LoadDriversGuides()

    Dim txtSQL          As String
    Dim i               As Long
    
    If Me.cmbOffice(0).ListIndex > -1 Then
        i = Me.cmbOffice(0).ItemData(Me.cmbOffice(0).ListIndex)
    Else
        i = -1
    End If
    txtSQL = "select dg_id,dg_name as dgname " & _
        "from vw_DriversGuides " & _
        "where office_id=" & i & _
        " order by dg_type,dg_name"
    Me.lstDG.clear
    Call LoadBox(lstDG, txtSQL, -1)
    
End Sub
Private Sub lstDG_Click()
    ShowDGRec
End Sub
Private Sub ShowDGRec()
    Dim txtSQL      As String
    Dim i           As Integer
    
    ClearEntryFields
    EnabFields False
    
    i = 0
    If Me.lstDG.ListIndex > -1 Then
        i = Me.lstDG.ItemData(Me.lstDG.ListIndex)
    End If
    If i > 0 Then
        txtSQL = "select * from drivers_guides " & _
            "where dg_id=" & i
        If ioATTEMPT(0, ioQUERY, txtSQL, adOpenForwardOnly, adLockReadOnly) >= 0 Then
            Me.txtFirstName = NullToS(RECSET(0)("first_name"))
            Me.txtLastName = NullToS(RECSET(0)("last_name"))
            Me.txtID = RECSET(0)("dg_id")
            Me.lstType.ListIndex = RECSET(0)("dg_type")
            EnabFields True
        End If
    End If
End Sub
Private Sub EnabFields(enMode As Boolean)
    Me.txtFirstName.enabled = enMode
    Me.txtLastName.enabled = enMode
    Me.cmbOffice(1).enabled = enMode
    Me.lstType.enabled = enMode
    Me.cmdDel.enabled = enMode
    Me.cmdSave.enabled = enMode
End Sub
Private Sub ClearEntryFields()
    Me.txtID = ""
    Me.txtFirstName = ""
    Me.txtLastName = ""
    Me.lstType.ListIndex = 0
    Me.cmbOffice(1).ListIndex = Me.cmbOffice(0).ListIndex
End Sub
