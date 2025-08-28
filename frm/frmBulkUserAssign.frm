VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{5C8CED40-8909-11D0-9483-00A0C91110ED}#1.0#0"; "MSDATREP.OCX"
Begin VB.Form frmBulkUserAssign 
   Caption         =   "Bulk User Security Assignments"
   ClientHeight    =   6930
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8925
   Icon            =   "frmBulkUserAssign.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6930
   ScaleWidth      =   8925
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fme 
      Caption         =   "sec groups"
      Height          =   2655
      Index           =   0
      Left            =   120
      TabIndex        =   6
      Top             =   3480
      Width           =   8415
      Begin MSDataRepeaterLib.DataRepeater DataRepeater1 
         Height          =   2265
         Left            =   120
         TabIndex        =   7
         Top             =   120
         Width           =   8175
         _ExtentX        =   14420
         _ExtentY        =   3995
         _StreamID       =   -1412567295
         _Version        =   393216
         RowIndicator    =   0   'False
         Appearance      =   0
         RowDividerStyle =   0
         Caption         =   "Use?  Security Group                                                                 Access Modes"
         BeginProperty RepeatedControlName {21FC0FC0-1E5C-11D1-A327-00AA00688B10} 
            _StreamID       =   -1412567295
            _Version        =   65536
            Name            =   "SecUserPrivs.ctlSecUserPrivs"
         EndProperty
         RepeaterBindings=   6
         BeginProperty RepeaterBinding(0) {7D21A594-FC9B-11D0-A320-00AA00688B10} 
            _StreamID       =   -1412567295
            _Version        =   65536
            PropertyName    =   "DeleteFlag"
            DataField       =   "delete_access"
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
         BeginProperty RepeaterBinding(1) {7D21A594-FC9B-11D0-A320-00AA00688B10} 
            _StreamID       =   -1412567295
            _Version        =   65536
            PropertyName    =   "GroupID"
            DataField       =   "group_id"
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
         BeginProperty RepeaterBinding(2) {7D21A594-FC9B-11D0-A320-00AA00688B10} 
            _StreamID       =   -1412567295
            _Version        =   65536
            PropertyName    =   "GroupName"
            DataField       =   "group_name"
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
         BeginProperty RepeaterBinding(3) {7D21A594-FC9B-11D0-A320-00AA00688B10} 
            _StreamID       =   -1412567295
            _Version        =   65536
            PropertyName    =   "ModifyFlag"
            DataField       =   "modify_access"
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
         BeginProperty RepeaterBinding(4) {7D21A594-FC9B-11D0-A320-00AA00688B10} 
            _StreamID       =   -1412567295
            _Version        =   65536
            PropertyName    =   "ReadFlag"
            DataField       =   "read_access"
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
         BeginProperty RepeaterBinding(5) {7D21A594-FC9B-11D0-A320-00AA00688B10} 
            _StreamID       =   -1412567295
            _Version        =   65536
            PropertyName    =   "UseGroup"
            DataField       =   "useit"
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
      End
   End
   Begin VB.PictureBox pboxB 
      Align           =   2  'Align Bottom
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   0
      ScaleHeight     =   495
      ScaleWidth      =   8925
      TabIndex        =   11
      Top             =   6435
      Width           =   8925
      Begin VB.CommandButton cmdAssign 
         Caption         =   "Assign Both"
         Height          =   375
         Index           =   2
         Left            =   7680
         TabIndex        =   16
         Top             =   120
         Width           =   1215
      End
      Begin VB.CommandButton cmdAssign 
         Caption         =   "Assign Row Groups"
         Height          =   375
         Index           =   1
         Left            =   5880
         TabIndex        =   15
         Top             =   120
         Width           =   1695
      End
      Begin VB.CommandButton cmdAssign 
         Caption         =   "Assign User Groups"
         Height          =   375
         Index           =   0
         Left            =   4080
         TabIndex        =   14
         Top             =   120
         Width           =   1695
      End
      Begin VB.CommandButton cmdRRow 
         Caption         =   "Reload Row Groups"
         Height          =   375
         Left            =   2040
         TabIndex        =   13
         Top             =   120
         Width           =   1815
      End
      Begin VB.CommandButton cmdRGroups 
         Caption         =   "Reload User Groups"
         Height          =   375
         Left            =   120
         TabIndex        =   12
         Top             =   120
         Width           =   1815
      End
   End
   Begin VB.Frame fme 
      Caption         =   "row groups"
      Height          =   2655
      Index           =   1
      Left            =   120
      TabIndex        =   8
      Top             =   3480
      Width           =   8175
      Begin VB.ListBox lstRowGroups 
         Columns         =   2
         ForeColor       =   &H00800000&
         Height          =   2085
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   9
         Top             =   240
         Width           =   7935
      End
   End
   Begin MSComctlLib.TabStrip TabStrip1 
      Height          =   255
      Left            =   120
      TabIndex        =   10
      Top             =   3480
      Width           =   7455
      _ExtentX        =   13150
      _ExtentY        =   450
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   1
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin VB.ListBox lstUsers 
      ForeColor       =   &H00000080&
      Height          =   2985
      Left            =   4920
      Style           =   1  'Checkbox
      TabIndex        =   4
      Top             =   360
      Width           =   3495
   End
   Begin VB.ListBox lstDept 
      ForeColor       =   &H00004000&
      Height          =   2985
      Left            =   2280
      Style           =   1  'Checkbox
      TabIndex        =   2
      Top             =   360
      Width           =   2655
   End
   Begin VB.ListBox lstOffice 
      ForeColor       =   &H00800000&
      Height          =   2985
      Left            =   120
      Style           =   1  'Checkbox
      TabIndex        =   0
      Top             =   360
      Width           =   2175
   End
   Begin VB.Label Label1 
      Caption         =   "Users"
      Height          =   255
      Index           =   2
      Left            =   4920
      TabIndex        =   5
      Top             =   120
      Width           =   1935
   End
   Begin VB.Label Label1 
      Caption         =   "Departments"
      Height          =   255
      Index           =   1
      Left            =   2280
      TabIndex        =   3
      Top             =   120
      Width           =   1935
   End
   Begin VB.Label Label1 
      Caption         =   "Offices"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   1935
   End
End
Attribute VB_Name = "frmBulkUserAssign"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim grpRS                   As ADODB.Recordset
Dim ugrpRS                  As ADODB.Recordset
Dim grpRowRS                As ADODB.Recordset
Dim WithEvents objRepCtl    As clsSecUserPrivs
Attribute objRepCtl.VB_VarHelpID = -1

Private Sub cmdAssign_Click(Index As Integer)

    Dim mResp           As VBA.VbMsgBoxResult
    Dim clRS            As ADODB.Recordset
    Dim c               As Long
    Dim x               As String
    
    'reposition on last record that was modified - the data repeater
    'doesn't update until record currency is changed
    ugrpRS.Move 0
    
    If Index = 1 Or Index = 2 Then
        If Me.lstRowGroups.selCount < 1 Then
            MsgBox "No row groups have been selected.", vbInformation, GetAppTitle
            GoTo CA_END
        End If
    End If
    If Index = 0 Or Index = 2 Then
        Set clRS = ugrpRS.Clone
        c = 0
        With clRS
            .MoveFirst
            Do Until .EOF
                If ![useit] Then c = c + 1
                .MoveNext
            Loop
        End With
        If c < 1 Then
            MsgBox "No user groups have been selected.", vbInformation, GetAppTitle
            GoTo CA_END
        End If
    End If
    
    x = "Ready to assign"
    If Index = 0 Or Index = 2 Then
        x = x & " user groups"
    End If
    If Index = 2 Then
        x = x & " and row groups"
    Else
        If Index = 1 Then
            x = x & " row groups"
        End If
    End If
    x = x & "?"
    mResp = MsgBox(x, vbQuestion + vbYesNo + vbDefaultButton1, GetAppTitle)
    If mResp = vbYes Then AssignUsers Index
    
CA_END:
    Exit Sub
End Sub
Private Sub cmdRGroups_Click()
    LoadGroups
    LoadUserGroups
End Sub
Private Sub cmdRRow_Click()
    LoadRowGroups
End Sub
Private Sub DataRepeater1_ActiveRowChanged()
    Dim i As Integer
    i = 1
End Sub
Private Sub DataRepeater1_RepeatedControlLoaded()
    Set objRepCtl = DataRepeater1.RepeatedControl.Events
End Sub

Private Sub Form_Activate()
    If gDBIdx <> 0 Then
        MsgBox "You must be signed onto the LIVE database to run this option.", vbInformation, GetAppTitle
        Unload Me
    End If
End Sub

Private Sub objRepCtl_DeleteFlagChange()
    Dim i   As Integer
    i = 1
End Sub
Private Sub objRepCtl_GroupIDChange()
    Dim i   As Integer
    i = 1
End Sub
Private Sub objRepCtl_GroupNameChange()
    Dim i   As Integer
    i = 1
End Sub
Private Sub objRepCtl_ModifyFlagChange()
    Dim i   As Integer
    i = 1
End Sub
Private Sub objRepCtl_ReadFlagChange()
    Dim i   As Integer
    i = 1
End Sub
Private Sub objRepCtl_UseGroupChange()
    Dim i   As Integer
    i = 1
End Sub
Private Sub TabStrip1_Click()
    SetVisFrame Me.TabStrip1.SelectedItem.Key
End Sub
Private Sub Form_Load()

    Dim i As Integer
    
    With Me.TabStrip1
        .tabs.clear
        .tabs.Add 1, "GROUPS", "User Groups"
        .tabs.Add 2, "ROW", "Row Groups"
    End With
    For i = Me.fme.LBound To Me.fme.UBound
        Me.fme(i).BorderStyle = vb6BorderStyleNone
        Me.fme(i).Caption = ""
    Next i
    LoadOfficeList
    LoadGroups
    LoadUserGroups
    LoadRowGroups
    SetVisFrame "GROUPS"
    
End Sub
Private Sub Form_Resize()
    
    Dim i   As Integer
    Dim h   As Long
    
    On Error Resume Next
    
    If Me.width < 9045 Then Me.width = 9045
    If Me.height < 5085 Then Me.height = 5085
    
    Me.lstOffice.width = Me.width * 2 / 9
    Me.Label1(1).Left = Me.lstOffice.Left + Me.lstOffice.width + 50
    Me.lstDept.Left = Me.Label1(1).Left
    Me.lstDept.width = Me.width * 3 / 9
    Me.Label1(2).Left = Me.lstDept.Left + Me.lstDept.width + 50
    Me.lstUsers.Left = Me.Label1(2).Left
    Me.lstUsers.width = Me.width - (Me.lstOffice.width + Me.lstDept.width + 300)

    h = Me.height * 3 / 7
    Me.lstDept.height = h
    Me.lstOffice.height = h
    Me.lstUsers.height = h
    Me.TabStrip1.Top = Me.lstDept.Top + Me.lstDept.height + 50
    h = Me.height - (Me.TabStrip1.Top + 450 + Me.pboxB.height)
    Me.TabStrip1.width = Me.width - (Me.TabStrip1.Left + 150)
    Me.TabStrip1.height = h
    For i = Me.fme.LBound To Me.fme.UBound
        With Me.fme(i)
            .Left = Me.TabStrip1.ClientLeft
            .Top = Me.TabStrip1.ClientTop
            .width = Me.TabStrip1.ClientWidth
            .height = Me.TabStrip1.ClientHeight
        End With
    Next i
    Me.DataRepeater1.height = Me.fme(0).height - 300
    Me.DataRepeater1.width = Me.fme(0).width - 150
    Me.lstRowGroups.width = Me.DataRepeater1.width
    Me.lstRowGroups.height = Me.DataRepeater1.height
    Me.cmdAssign(2).Left = Me.width - (Me.cmdAssign(2).width + 150)
    Me.cmdAssign(1).Left = Me.width - (Me.cmdAssign(1).width + Me.cmdAssign(2).width + 150)
    Me.cmdAssign(0).Left = Me.width - (Me.cmdAssign(1).width + Me.cmdAssign(2).width + Me.cmdAssign(0).width + 150)
End Sub
Private Sub lstDept_Click()
    ShowUsers
End Sub
Private Sub lstOffice_Click()
    ShowDepartments
End Sub
Private Sub ShowDepartments()

    Dim txtSQL          As String
    Dim inTxt           As String
    Dim i               As Integer
    Dim c               As Integer
    Dim b               As Boolean
    
    inTxt = ""
    c = 0
    With Me.lstOffice
        For i = 0 To .ListCount - 1
            If .Selected(i) Then
                If c > 0 Then inTxt = inTxt & ","
                inTxt = inTxt & .ItemData(i)
                c = c + 1
            End If
        Next i
    End With
    Me.lstDept.clear
    
    txtSQL = "select department_id, " & _
        "rtrim(ltrim(department)) + ' (' + rtrim(ltrim(office_name)) + ')' as department_name " & _
        "from department " & _
        "inner join office on department.office_id=office.office_id " & _
        "where department.office_id in (" & inTxt & _
        ") order by office_name,department"

    If c > 0 Then Call LoadBox(lstDept, txtSQL, -1)

End Sub
Private Sub ShowUsers()
    Dim txtSQL          As String
    Dim inTxt1          As String
    Dim inTxt2          As String
    Dim i               As Integer
    Dim c1              As Integer
    Dim C2              As Integer
    Dim b               As Boolean
    
    inTxt1 = ""
    inTxt2 = ""
    c1 = 0
    C2 = 0
    With Me.lstOffice
        For i = 0 To .ListCount - 1
            If .Selected(i) Then
                If c1 > 0 Then inTxt1 = inTxt1 & ","
                inTxt1 = inTxt1 & .ItemData(i)
                c1 = c1 + 1
            End If
        Next i
    End With
    With Me.lstDept
        For i = 0 To .ListCount - 1
            If .Selected(i) Then
                If C2 > 0 Then inTxt2 = inTxt2 & ","
                inTxt2 = inTxt2 & .ItemData(i)
                C2 = C2 + 1
            End If
        Next i
    End With
    Me.lstUsers.clear
    
    txtSQL = "select usr_uid, " & _
        "ltrim(rtrim(usr_id)) + ' - ' + rtrim(ltrim(office_name)) + ' ' + ltrim(rtrim(department)) as usr " & _
        "from users as u " & _
        "inner join office as o on u.office_id=o.office_id " & _
        "inner join department as d on u.department_id=d.department_id " & _
        "where u.office_id in (" & inTxt1 & ") and " & _
        "u.department_id in (" & inTxt2 & ") " & _
        "Order By office_name , department, usr_id"

    If c1 > 0 And C2 > 0 Then Call LoadBox(lstUsers, txtSQL, -1)
End Sub
Private Sub LoadOfficeList()

    Dim txtSQL          As String
    Dim i               As Integer
    Dim b               As Boolean
    
    txtSQL = "select office_id,rtrim(ltrim(office_name)) as office_name " & _
        "from office order by office_name"
    Me.lstOffice.clear
    Call LoadBox(lstOffice, txtSQL, -1)

End Sub
Private Sub LoadGroups()

    Dim rsSQL       As String
    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim f           As ADODB.Field
    Dim x           As String
    Dim osp         As VB6MousePointer
    
    osp = GetMousePointer
    rsOpen = False
    On Error GoTo LMC_ERR
    
    rsSQL = "select * from secGroups " & _
        "order by group_name"
    Set rs = New ADODB.Recordset
    Set grpRS = New ADODB.Recordset
    rs.Open rsSQL, gDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    
    With rs
        For Each f In .fields
            grpRS.fields.Append f.Name, f.Type, f.DefinedSize, adFldMayBeNull
        Next
        grpRS.Open
        Do Until .EOF
            grpRS.AddNew
            For Each f In .fields
                grpRS(f.Name).Value = f.Value
            Next
            grpRS.Update
            .MoveNext
        Loop
    End With
    
LMC_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LMC_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LMC_END
End Sub
Private Sub LoadRowGroups()

    Dim rsSQL       As String
    Dim x           As String
    Dim osp         As VB6MousePointer
    
    osp = GetMousePointer
    On Error GoTo LMC_ERR
    
    rsSQL = "select * from secRowGroups " & _
        "order by secrowgroup_name"
    Set grpRowRS = New ADODB.Recordset
    grpRowRS.Open rsSQL, gDB, adOpenForwardOnly, adLockReadOnly
    Me.lstRowGroups.clear
    
    With grpRowRS
        Do Until .EOF
            x = ![secrowgroup_name]
            x = x & " (" & ![secrowgroup_id] & ")"
            Me.lstRowGroups.AddItem x
            .MoveNext
        Loop
    End With
    
LMC_END:
    On Error Resume Next
    SetMousePointer osp
    Exit Sub
LMC_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LMC_END
End Sub
Private Sub LoadUserGroups()

    Dim i       As Integer
    Dim g       As Long
    Dim b       As Boolean
    Dim rsSQL   As String
    Dim rs      As ADODB.Recordset
    Dim f       As ADODB.Field
    Dim m       As Boolean
    
    Set rs = New ADODB.Recordset
    Set ugrpRS = Nothing
    Set ugrpRS = New ADODB.Recordset
    
    With grpRS
        ugrpRS.fields.Append "group_id", adInteger, 4, adFldMayBeNull
        ugrpRS.fields.Append "group_name", adVarChar, 100, adFldMayBeNull
        ugrpRS.fields.Append "useit", adBoolean, 4, adFldMayBeNull
        ugrpRS.fields.Append "read_access", adBoolean, 4, adFldMayBeNull
        ugrpRS.fields.Append "modify_access", adBoolean, 4, adFldMayBeNull
        ugrpRS.fields.Append "delete_access", adBoolean, 4, adFldMayBeNull
        ugrpRS.Open
        .MoveFirst
        Do Until .EOF
            ugrpRS.AddNew
            ugrpRS("useit") = False
            ugrpRS("read_access") = False
            ugrpRS("modify_access") = False
            ugrpRS("delete_access") = False
            ugrpRS("group_id") = ![group_id]
            ugrpRS("group_name") = ![group_name]
            ugrpRS.Update
            .MoveNext
        Loop
    End With
    Set Me.DataRepeater1.DataSource = ugrpRS
    Me.DataRepeater1.Refresh
    
End Sub
Private Sub SetVisFrame(selKey As String)
    Dim i As Integer
    For i = Me.fme.LBound To Me.fme.UBound
        Me.fme(i).Visible = False
    Next i
    Select Case selKey
        Case "GROUPS"
            Me.fme(0).Visible = True
        Case "ROW"
            Me.fme(1).Visible = True
    End Select
End Sub
Private Sub AssignUsers(assignMode As Integer)

    Dim i                   As Integer
    Dim j                   As Integer
    Dim tranON              As Boolean
    Dim usrTxt              As String
    Dim uc                  As Integer
    Dim g                   As Long
    Dim usrUID              As Long
    Dim txtSQL              As String
    Dim clRS                As ADODB.Recordset
    Dim smp                 As VB6MousePointer
    
    smp = GetMousePointer
    On Error GoTo AU_ERR
    
    usrTxt = ""
    uc = 0
    tranON = False
    
    For i = 0 To Me.lstUsers.ListCount - 1
        If Me.lstUsers.Selected(i) Then
            If uc > 0 Then usrTxt = usrTxt & ","
            usrTxt = usrTxt & Me.lstUsers.ItemData(i)
            uc = uc + 1
        End If
    Next i
    If uc < 1 Then
        MsgBox "No users selected for update.", vbInformation, GetAppTitle
        GoTo AU_END
    End If
    
    SetMousePointer vb6Hourglass
    gDB.BeginTrans
    tranON = True
    
    If assignMode = 0 Or assignMode = 2 Then
        txtSQL = "DELETE FROM secGroupUsers " & _
            "where usr_uid in (" & usrTxt & ")"
        gDB.Execute txtSQL
    End If
    If assignMode = 1 Or assignMode = 2 Then
        txtSQL = "DELETE FROM secRowGroupUsers " & _
            "where usr_uid in (" & usrTxt & ")"
        gDB.Execute txtSQL
    End If
    
    If assignMode = 0 Or assignMode = 2 Then
        Set clRS = ugrpRS.Clone
        For i = 0 To Me.lstUsers.ListCount - 1
            If Me.lstUsers.Selected(i) Then
                usrUID = Me.lstUsers.ItemData(i)
                txtSQL = ""
                With clRS
                    .MoveFirst
                    Do Until .EOF
                        If ![useit] Then
                            If Len(txtSQL) > 0 Then txtSQL = txtSQL & "; "
                            txtSQL = txtSQL & "INSERT INTO secGroupUsers " & _
                                "( usr_uid,group_id,read_access,modify_access,delete_access,disabled) " & _
                                "VALUES (" & usrUID & " , " & ![group_id] & "," & _
                                BoolToInt(![read_access]) & "," & _
                                BoolToInt(![modify_access]) & "," & _
                                BoolToInt(![delete_access]) & ",0)"
                        End If
                        .MoveNext
                    Loop
                End With
                gDB.Execute txtSQL
            End If
        Next i
    End If
    
    If assignMode = 1 Or assignMode = 2 Then
        For i = 0 To Me.lstUsers.ListCount - 1
            If Me.lstUsers.Selected(i) Then
                usrUID = Me.lstUsers.ItemData(i)
                txtSQL = ""
                For j = 0 To Me.lstRowGroups.ListCount - 1
                    If Me.lstRowGroups.Selected(j) Then
                        g = GetIdxPart(Me.lstRowGroups.List(j))
                        If Len(txtSQL) > 0 Then txtSQL = txtSQL & "; "
                        txtSQL = txtSQL & "INSERT INTO secRowGroupUsers " & _
                            "( usr_uid,sec_rowgroup_id) " & _
                            "VALUES (" & usrUID & ", " & g & ")"
                    End If
                Next j
                gDB.Execute txtSQL
            End If
        Next i
    End If
    
    gDB.CommitTrans
    tranON = False
    MsgBox "Security assignments were successful.", vbInformation, GetAppTitle
    
AU_END:
    On Error Resume Next
    If tranON Then
        tranON = False
        gDB.RollbackTrans
    End If
    SetMousePointer smp
    Exit Sub
AU_ERR:
    Ehandler Err.Number, Err.Description
    GoTo AU_END
End Sub
Private Function GetIdxPart(strOptString As String) As Long
    Dim l   As Long
    Dim b   As Long
    Dim i   As Long
    Dim x   As String
    
    On Error Resume Next
    
    GetIdxPart = 0
    x = Trim$(strOptString)
    l = Len(x)
    If l > 0 Then
        i = l - 2
        b = 0
        Do Until b > 0 Or i < 1
            If mId$(x, i, 1) = "(" Then
                b = i
            Else
                i = i - 1
            End If
        Loop
        If b > 0 Then
            GetIdxPart = CLng(mId$(x, b + 1, l - (b + 1)))
        End If
    End If
End Function
