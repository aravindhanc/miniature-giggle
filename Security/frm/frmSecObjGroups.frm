VERSION 5.00
Begin VB.Form frmSecObjGroups 
   Caption         =   "Object Access Groups"
   ClientHeight    =   4965
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8040
   LinkTopic       =   "Form1"
   ScaleHeight     =   4965
   ScaleWidth      =   8040
   Begin VB.PictureBox pBox 
      Height          =   4935
      Index           =   1
      Left            =   3960
      ScaleHeight     =   4875
      ScaleWidth      =   3915
      TabIndex        =   9
      Top             =   0
      Width           =   3975
      Begin VB.CommandButton cmdClear 
         Caption         =   "Clear"
         Height          =   375
         Index           =   0
         Left            =   1320
         TabIndex        =   12
         Top             =   4320
         Width           =   1095
      End
      Begin VB.CommandButton cmdAssign 
         Caption         =   "Assign"
         Height          =   375
         Left            =   120
         TabIndex        =   11
         Top             =   4320
         Width           =   1095
      End
      Begin VB.ListBox lstGroups 
         ForeColor       =   &H00800000&
         Height          =   4110
         Left            =   0
         Style           =   1  'Checkbox
         TabIndex        =   10
         Top             =   0
         Width           =   3615
      End
   End
   Begin VB.PictureBox pBox 
      Align           =   3  'Align Left
      Height          =   4965
      Index           =   0
      Left            =   0
      ScaleHeight     =   4905
      ScaleWidth      =   3795
      TabIndex        =   0
      Top             =   0
      Width           =   3855
      Begin VB.CommandButton cmdClear 
         Caption         =   "Clear"
         Height          =   375
         Index           =   1
         Left            =   120
         TabIndex        =   13
         Top             =   4320
         Width           =   1095
      End
      Begin VB.ListBox lstObj 
         Height          =   3210
         Index           =   5
         Left            =   0
         Style           =   1  'Checkbox
         TabIndex        =   8
         Top             =   480
         Width           =   3495
      End
      Begin VB.ListBox lstObj 
         Height          =   3660
         Index           =   4
         Left            =   0
         Style           =   1  'Checkbox
         TabIndex        =   7
         Top             =   480
         Width           =   3495
      End
      Begin VB.ListBox lstObj 
         Height          =   3660
         Index           =   3
         Left            =   0
         Style           =   1  'Checkbox
         TabIndex        =   6
         Top             =   480
         Width           =   3495
      End
      Begin VB.ListBox lstObj 
         Height          =   3660
         Index           =   2
         Left            =   0
         Style           =   1  'Checkbox
         TabIndex        =   5
         Top             =   480
         Width           =   3015
      End
      Begin VB.ListBox lstObj 
         Height          =   3660
         Index           =   1
         Left            =   0
         Style           =   1  'Checkbox
         TabIndex        =   4
         Top             =   480
         Width           =   3015
      End
      Begin VB.ListBox lstObj 
         Height          =   3660
         Index           =   0
         Left            =   0
         Style           =   1  'Checkbox
         TabIndex        =   3
         Top             =   480
         Width           =   3015
      End
      Begin VB.ComboBox cmbObjType 
         Height          =   315
         Left            =   960
         TabIndex        =   1
         Text            =   "cmbObjType"
         Top             =   120
         Width           =   2655
      End
      Begin VB.Label Label1 
         Caption         =   "Type"
         Height          =   375
         Left            =   120
         TabIndex        =   2
         Top             =   120
         Width           =   495
      End
   End
End
Attribute VB_Name = "frmSecObjGroups"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmbObjType_Click()
    ShowObjFrame CInt(Me.cmbObjType.ListIndex)
End Sub
Private Sub cmdAssign_Click()
    AssignToObjects
End Sub
Private Sub cmdClear_Click(Index As Integer)
    Dim i   As Integer
    Select Case Index
        Case 0
            With Me.lstGroups
                For i = 0 To .ListCount - 1
                    .Selected(i) = False
                Next i
            End With
        Case 1
            With Me.lstObj(Me.cmbObjType.ListIndex)
                For i = 0 To .ListCount - 1
                    .Selected(i) = False
                Next i
            End With
    End Select
End Sub
Private Sub Form_Activate()
    If gDBIdx <> 0 Then
        MsgBox "You must be signed onto the LIVE database to run this option.", vbInformation, GetAppTitle
        Unload Me
    End If
End Sub
Private Sub Form_Load()
    With Me.cmbObjType
        .clear
        .AddItem "Menu Definitions"
        .AddItem "Menus"
        .AddItem "Menu Topics"
        .AddItem "Forms"
        .AddItem "Reports"
        .AddItem "Modules or Applications"
    End With
    LoadDefList
    LoadMenuList
    LoadTopicList
    LoadObjectList
    LoadGroups
    Me.cmbObjType.ListIndex = 0
    cmbObjType_Click
End Sub
Private Sub ShowObjFrame(Index As Integer)
    Dim i   As Integer
    For i = Me.lstObj.LBound To Me.lstObj.UBound
        Me.lstObj(i).Visible = False
    Next i
    Me.lstObj(Index).Visible = True
End Sub
Private Sub LoadDefList()

    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    Dim osp         As VB6MousePointer
    
    osp = GetMousePointer
    rsOpen = False
    On Error GoTo LMC_ERR
    
    Me.lstObj(0).clear
    rsSQL = "select * from secObjects " & _
        "where obj_type=0 and disabled=0 order by obj_default_desc"
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    
    With rs
        Do Until .EOF
            Me.lstObj(0).AddItem ![obj_default_desc] & _
                    " (" & ![obj_id] & ")"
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
Private Sub LoadMenuList()

    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    Dim osp         As VB6MousePointer
    
    osp = GetMousePointer
    rsOpen = False
    On Error GoTo LMC_ERR
    
    Me.lstObj(1).clear
    rsSQL = "select * from secObjects " & _
        "where obj_type=1 and disabled=0 order by obj_default_desc"
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    
    With rs
        Do Until .EOF
            Me.lstObj(1).AddItem ![obj_default_desc] & _
                    " (" & ![obj_id] & ")"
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
Private Sub LoadTopicList()

    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    
    Dim osp         As VB6MousePointer
    
    osp = GetMousePointer
    rsOpen = False
    On Error GoTo LMC_ERR
    
    Me.lstObj(2).clear
    rsSQL = "select * from secObjects " & _
        "where obj_type=2 and disabled=0 order by obj_default_desc"
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    
    With rs
        Do Until .EOF
            Me.lstObj(2).AddItem ![obj_default_desc] & _
                    " (" & ![obj_id] & ")"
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
Private Sub LoadObjectList()

    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    Dim f           As ADODB.Field
    Dim x           As String
    Dim i           As Integer
    
    Dim osp         As VB6MousePointer
    
    osp = GetMousePointer
    rsOpen = False
    Me.lstObj(3).clear
    Me.lstObj(4).clear
    Me.lstObj(5).clear
    On Error GoTo SOL_ERR
    
    rsSQL = "select " & _
        "obj_id, ObjectType, obj_type, Disabled, " & _
        "obj_name, " & _
        "obj_default_desc, " & _
        "obj_comment " & _
        "from vw_secObjectView where obj_type > 2 and disabled=0 "
    rsSQL = rsSQL & " order by obj_default_desc"
    
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    
    With rs
        Do Until .EOF
            x = ![obj_default_desc]
            x = x & ", " & ![ObjectType]
            x = x & " (" & ![obj_id] & ")"
            Select Case ![obj_type]
                Case 3
                    i = 3
                Case 4
                    i = 4
                Case Else
                    i = 5
            End Select
            Me.lstObj(i).AddItem x
            .MoveNext
        Loop
    End With
    
SOL_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
SOL_ERR:
    Ehandler Err.Number, Err.Description
    GoTo SOL_END
End Sub
Private Sub LoadGroups()

    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    Dim x           As String
    
    Dim osp         As VB6MousePointer
    
    osp = GetMousePointer
    rsOpen = False
    On Error GoTo LMC_ERR
    
    Me.lstGroups.clear
    rsSQL = "select * from secGroups where disabled=0 " & _
        "order by group_name"
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    
    With rs
        Do Until .EOF
            x = ![group_name]
            If ![group_admin] = True Then x = x & ", Administrator"
            x = x & " (" & ![group_id] & ")"
            Me.lstGroups.AddItem x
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
Private Sub AssignToObjects()

    Dim rs              As ADODB.Recordset
    Dim rsOpen          As Boolean
    Dim rsSQL           As String
    
    Dim groupType       As Long
    Dim oIdx            As Integer
    Dim tko             As Long
    Dim tkg             As Long
    
    Dim i               As Integer
    Dim j               As Integer
    Dim c               As Long
    Dim x               As String
    Dim r               As Long
    Dim inLst           As String
    Dim grLst           As String
    Dim osp             As VB6MousePointer
    
    osp = GetMousePointer
    rsOpen = False
    On Error GoTo ATO_ERR
    
    oIdx = Me.cmbObjType.ListIndex
    Select Case oIdx
        Case 0  'Def
            groupType = 1
        Case 1  'Menu
            groupType = 2
        Case 3  'Topic
            groupType = 3
        Case Else   'Object
            groupType = 4
    End Select

    rsSQL = "delete from secObjectsGroups " & _
        "where obj_id in "
    
    inLst = "("
    c = 0
    
    With Me.lstObj(oIdx)
        For i = 0 To .ListCount - 1
            If .Selected(i) Then
                If c > 0 Then x = x & ","
                inLst = inLst & GetIdxPart(.List(i))
                c = c + 1
            End If
        Next i
    End With
    If c < 1 Then GoTo ATO_END
    inLst = inLst & ")"
    rsSQL = rsSQL & inLst
    
    SetMousePointer vb6Hourglass
    gDB.Execute rsSQL, r
    
    Set rs = New ADODB.Recordset
    rsSQL = "select * from SecObjectsGroups where group_id = -1"
    rs.Open rsSQL, gDB, adOpenDynamic, adLockOptimistic
    rsOpen = True
    r = 0
    
    With rs
        For i = 0 To Me.lstObj(oIdx).ListCount - 1
            If Me.lstObj(oIdx).Selected(i) Then
                tko = GetIdxPart(Me.lstObj(oIdx).List(i))
                For j = 0 To Me.lstGroups.ListCount - 1
                    If Me.lstGroups.Selected(j) Then
                        tkg = GetIdxPart(Me.lstGroups.List(j))
                        .AddNew
                        ![obj_id] = tko
                        ![group_id] = tkg
                        .Update
                        r = r + 1
                    End If
                Next j
            End If
        Next i
    End With
    
    SetMousePointer vb6Normal
    MsgBox "Records inserted=" & r, vbInformation, GetAppTitle
    
ATO_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
ATO_ERR:
    Ehandler Err.Number, Err.Description
    GoTo ATO_END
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
Private Sub Form_Resize()
    
    Dim i       As Integer
    Dim h       As Long
    
    On Error Resume Next
    
    i = Me.ScaleWidth / 2
    Me.pBox(0).width = i
    Me.pBox(1).width = i
    Me.pBox(1).Left = Me.pBox(0).width + 50
    
    Me.pBox(1).height = Me.pBox(0).height
    Me.cmdClear(0).Top = Me.pBox(0).height - (Me.cmdClear(0).height + 150)
    Me.cmdClear(1).Top = Me.cmdClear(0).Top
    Me.cmdAssign.Top = Me.cmdClear(0).Top
    
    h = Me.pBox(0).ScaleHeight - (Me.cmbObjType.Top + Me.cmbObjType.height + Me.cmdClear(0).height + 300)
    For i = Me.lstObj.LBound To Me.lstObj.UBound
        Me.lstObj(i).height = h
        Me.lstObj(i).width = Me.pBox(0).ScaleWidth
        Me.lstObj(i).Left = Me.pBox(0).ScaleLeft
    Next i
    
    Me.lstGroups.height = Me.pBox(1).ScaleHeight - (Me.cmdClear(0).height + 300)
    Me.lstGroups.width = Me.pBox(1).ScaleWidth
    Me.lstGroups.Left = Me.pBox(1).ScaleLeft
    
End Sub
