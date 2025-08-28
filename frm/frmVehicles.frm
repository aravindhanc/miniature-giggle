VERSION 5.00
Begin VB.Form frmVehicles 
   Caption         =   "Vehicles"
   ClientHeight    =   4380
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6900
   Icon            =   "frmVehicles.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   4380
   ScaleWidth      =   6900
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame frameDets 
      Height          =   3735
      Left            =   2640
      TabIndex        =   3
      Top             =   480
      Width           =   4095
      Begin VB.TextBox txtCap 
         Height          =   285
         Left            =   2400
         TabIndex        =   17
         Top             =   2160
         Width           =   1335
      End
      Begin VB.TextBox txtRego 
         Height          =   285
         Left            =   2400
         TabIndex        =   15
         Top             =   1800
         Width           =   1335
      End
      Begin VB.TextBox txtID 
         Height          =   285
         Left            =   2640
         Locked          =   -1  'True
         TabIndex        =   10
         Top             =   240
         Width           =   1095
      End
      Begin VB.TextBox txtDesc 
         Height          =   285
         Left            =   240
         TabIndex        =   9
         Top             =   960
         Width           =   3495
      End
      Begin VB.TextBox txtShortDesc 
         Height          =   285
         Left            =   2400
         TabIndex        =   8
         Top             =   1440
         Width           =   1335
      End
      Begin VB.ComboBox cmbOffice 
         Height          =   315
         Index           =   1
         Left            =   1320
         TabIndex        =   7
         Top             =   2520
         Width           =   2415
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "Add"
         Height          =   375
         Left            =   240
         TabIndex        =   6
         Top             =   3000
         Width           =   1095
      End
      Begin VB.CommandButton cmdDel 
         Caption         =   "Delete"
         Height          =   375
         Left            =   1560
         TabIndex        =   5
         Top             =   3000
         Width           =   1095
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "Save"
         Height          =   375
         Left            =   2880
         TabIndex        =   4
         Top             =   3000
         Width           =   1095
      End
      Begin VB.Label Label2 
         Caption         =   "Capacity"
         Height          =   255
         Index           =   4
         Left            =   240
         TabIndex        =   18
         Top             =   2160
         Width           =   1695
      End
      Begin VB.Label Label2 
         Caption         =   "Registration Number"
         Height          =   255
         Index           =   3
         Left            =   240
         TabIndex        =   16
         Top             =   1800
         Width           =   1695
      End
      Begin VB.Label Label2 
         Caption         =   "ID"
         Height          =   255
         Index           =   0
         Left            =   2160
         TabIndex        =   14
         Top             =   240
         Width           =   375
      End
      Begin VB.Label Label2 
         Caption         =   "Full Description"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   13
         Top             =   600
         Width           =   2175
      End
      Begin VB.Label Label2 
         Caption         =   "Short Description"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   12
         Top             =   1440
         Width           =   1455
      End
      Begin VB.Label Label1 
         Caption         =   "Office"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   11
         Top             =   2520
         Width           =   855
      End
   End
   Begin VB.ListBox lstVehicles 
      ForeColor       =   &H00800000&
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
      Width           =   4935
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
Attribute VB_Name = "frmVehicles"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Private Sub cmbOffice_Click(Index As Integer)
    If Index = 0 Then
        EnabFields False
        ClearEntryFields
        LoadVehicles
    End If
End Sub
Private Sub cmdAdd_Click()
    ClearEntryFields
    EnabFields True
    Me.cmdDel.enabled = False
    Me.txtDesc.SetFocus
End Sub
Private Sub cmdDel_Click()
    
    Dim mResp   As Integer
    Dim txtSQL  As String
    
    mResp = MsgBox("Delete this record?", _
            vbYesNo + vbDefaultButton2 + vbQuestion, _
            GetAppTitle)
    If mResp = vbYes Then
        txtSQL = "delete from vehicles where vehicle_id=" & Me.txtID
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
    txtSQL = "select * from vehicles " & _
        "where vehicle_id=" & i
    SetMousePointer vb6Hourglass
    
    rs.Open txtSQL, gDB, adOpenDynamic, adLockOptimistic
    If i = -1 Then rs.AddNew
    With rs
        .Fields("vehicle_desc") = Me.txtDesc
        .Fields("vehicle_short_desc") = Me.txtShortDesc
        .Fields("rego") = Me.txtRego
        .Fields("capacity") = Me.txtCap
        .Fields("office_id") = Me.cmbOffice(1).ItemData(Me.cmbOffice(1).ListIndex)
        .Update
        Me.txtID = .Fields("vehicle_id")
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
Private Sub LoadVehicles()

    Dim txtSQL          As String
    Dim i               As Long
    
    If Me.cmbOffice(0).ListIndex > -1 Then
        i = Me.cmbOffice(0).ItemData(Me.cmbOffice(0).ListIndex)
    Else
        i = -1
    End If
 
    txtSQL = "select vehicle_id,vehicle_desc " & _
        "from vehicles " & _
        "where office_id=" & i & _
        " order by vehicle_desc"
    Me.lstVehicles.clear
    Call LoadBox(lstVehicles, txtSQL, -1)
    
End Sub
Private Sub ShowVehicleRec()
    Dim txtSQL      As String
    Dim i           As Integer
    
    ClearEntryFields
    EnabFields False
    
    i = 0
    If Me.lstVehicles.ListIndex > -1 Then
        i = Me.lstVehicles.ItemData(Me.lstVehicles.ListIndex)
    End If
    If i > 0 Then
        txtSQL = "select * from vehicles " & _
            "where vehicle_id=" & i
        If ioATTEMPT(0, ioQUERY, txtSQL, adOpenForwardOnly, adLockReadOnly) >= 0 Then
            Me.txtDesc = NullToS(RECSET(0)("vehicle_desc"))
            Me.txtShortDesc = NullToS(RECSET(0)("vehicle_short_desc"))
            Me.txtCap = RECSET(0)("capacity")
            Me.txtRego = NullToS(RECSET(0)("rego"))
            Me.txtID = RECSET(0)("vehicle_id")
            Me.cmbOffice(1).ListIndex = Me.cmbOffice(0).ListIndex
            EnabFields True
        End If
    End If
End Sub
Private Sub EnabFields(enMode As Boolean)
    Me.txtCap.enabled = enMode
    Me.txtDesc.enabled = enMode
    Me.txtRego.enabled = enMode
    Me.txtShortDesc.enabled = enMode
    Me.cmbOffice(1).enabled = enMode
    Me.cmdDel.enabled = enMode
    Me.cmdSave.enabled = enMode
End Sub
Private Sub ClearEntryFields()
    Me.txtID = ""
    Me.txtCap = ""
    Me.txtDesc = ""
    Me.txtRego = ""
    Me.txtShortDesc = ""
    Me.cmbOffice(1).ListIndex = Me.cmbOffice(0).ListIndex
End Sub
Private Sub lstVehicles_Click()
    ShowVehicleRec
End Sub
Private Sub txtCap_KeyPress(KeyAscii As Integer)
    If KeyAscii <> 13 And KeyAscii <> 8 Then
        If Not cv.VerifyIntChar(KeyAscii) Then KeyAscii = 0
    End If
End Sub
