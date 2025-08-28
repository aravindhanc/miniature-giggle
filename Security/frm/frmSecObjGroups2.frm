VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmSecObjGroups2 
   Caption         =   "Object Access Groups (by Group)"
   ClientHeight    =   4740
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6360
   LinkTopic       =   "Form1"
   ScaleHeight     =   4740
   ScaleWidth      =   6360
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   2400
      Top             =   360
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   393216
   End
   Begin VB.PictureBox pBox 
      Height          =   4365
      Index           =   0
      Left            =   0
      ScaleHeight     =   4305
      ScaleWidth      =   7980
      TabIndex        =   0
      Top             =   0
      Width           =   8040
      Begin MSComctlLib.ListView lstObj 
         Height          =   2775
         Index           =   0
         Left            =   120
         TabIndex        =   10
         Top             =   960
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   4895
         View            =   1
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         Checkboxes      =   -1  'True
         _Version        =   393217
         Icons           =   "ImageList1"
         SmallIcons      =   "ImageList1"
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   1
         NumItems        =   0
      End
      Begin VB.CommandButton cmdAssign 
         Caption         =   "Assign Selected Items"
         Height          =   375
         Index           =   1
         Left            =   4440
         TabIndex        =   8
         Top             =   3840
         Width           =   1815
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "Clear"
         Height          =   375
         Index           =   1
         Left            =   3240
         TabIndex        =   7
         Top             =   3840
         Width           =   1095
      End
      Begin VB.CommandButton cmdAssign 
         Caption         =   "Select All"
         Height          =   375
         Index           =   0
         Left            =   1920
         TabIndex        =   4
         Top             =   3840
         Width           =   1095
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "Clear"
         Height          =   375
         Index           =   0
         Left            =   120
         TabIndex        =   3
         Top             =   3840
         Width           =   1095
      End
      Begin VB.ComboBox cmbGroups 
         Height          =   315
         Left            =   960
         TabIndex        =   1
         Text            =   "cmbGroups"
         Top             =   120
         Width           =   5295
      End
      Begin MSComctlLib.ListView lstObj 
         Height          =   2655
         Index           =   1
         Left            =   3240
         TabIndex        =   9
         Top             =   960
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   4683
         View            =   1
         MultiSelect     =   -1  'True
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         Checkboxes      =   -1  'True
         _Version        =   393217
         Icons           =   "ImageList1"
         SmallIcons      =   "ImageList1"
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         NumItems        =   0
      End
      Begin VB.Label lblGroup 
         Caption         =   "Objects in group"
         Height          =   255
         Index           =   1
         Left            =   3240
         TabIndex        =   6
         Top             =   600
         Width           =   1935
      End
      Begin VB.Label lblGroup 
         Caption         =   "Objects not in group"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   5
         Top             =   600
         Width           =   2655
      End
      Begin VB.Label Label1 
         Caption         =   "Group"
         Height          =   375
         Index           =   0
         Left            =   120
         TabIndex        =   2
         Top             =   120
         Width           =   495
      End
   End
End
Attribute VB_Name = "frmSecObjGroups2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmbGroups_Click()
    Dim i       As Long
    i = GetIdxPart(Me.cmbGroups)
    LoadObjectList i
End Sub
Private Sub cmdAssign_Click(Index As Integer)
    Dim i   As Integer
    Select Case Index
        Case 0
            With Me.lstObj(0)
                For i = 1 To .ListItems.count
                    .ListItems(i).checked = True
                Next i
            End With
        Case 1
            AssignToObjects
        End Select
End Sub
Private Sub cmdClear_Click(Index As Integer)
    Dim i   As Integer
    Select Case Index
        Case 0
            With Me.lstObj(0)
                For i = 1 To .ListItems.count
                    .ListItems(i).checked = False
                Next i
            End With
        Case 1
            With Me.lstObj(1)
                For i = 1 To .ListItems.count
                    .ListItems(i).checked = False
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
    LoadImageList
    LoadGroups
    Me.cmbGroups.ListIndex = 0
    cmbGroups_Click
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
Private Sub LoadObjectList(groupId As Long)

    Dim rs          As ADODB.Recordset
    Dim cmd         As ADODB.Command
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    Dim f           As ADODB.Field
    Dim l           As ListItem
    Dim txtIC       As String
    Dim icIDX       As Integer
    Dim x           As String
    Dim i           As Integer
    Dim oldWidth(0 To 1)    As Long
    
    Dim osp         As VB6MousePointer
    
    osp = GetMousePointer
    rsOpen = False
    
'===============================================================
'
'   AAAARRRRRRRGGGGGG!!!!!!!!!!!!
'
'   This code resizes the controls to make them narrow, then
'   changes them back to the way they were before.
'
'   For some stupid reason the list view control tries to be
'   smart and figure out the appropriate column width. Problem
'   is, like most Microsoft software, it doesn't work.
'
'   Thanks again Bill.
'
'===============================================================

    oldWidth(0) = Me.lstObj(0).width
    oldWidth(1) = Me.lstObj(1).width
    Me.lstObj(0).ListItems.clear
    Me.lstObj(1).ListItems.clear
    On Error GoTo SOL_ERR
    SetMousePointer vb6Hourglass
    
    rsSQL = "usp_secListObjByGroup"
    Set cmd = SetSQLStoredProc(rsSQL, gDB, "@groupID", groupId)
    Set rs = cmd.Execute
    rsOpen = True
    Me.lstObj(0).width = 500
    Me.lstObj(1).width = 500
    
    With rs
        Do Until .EOF
            If ![disabled] = 0 Then
                txtIC = ObjectIconText(intNullToZero(![obj_type]), 1)
                icIDX = Me.ImageList1.ListImages(txtIC).Index
                x = ![obj_default_desc] & ", " & ![ObjectType] & _
                     " (" & ![obj_id] & ")"
                If ![group_id] = groupId Then
                    i = 1
                Else
                    i = 0
                End If
                Me.lstObj(i).ListItems.Add , "K" & CStr(![obj_id]), x, icIDX, icIDX
            End If
            .MoveNext
        Loop
    End With
    
    'set all items in assigned list to "on"
    For i = 1 To Me.lstObj(1).ListItems.count
        Me.lstObj(1).ListItems(i).checked = True
    Next i
    
SOL_END:
    On Error Resume Next
    
    'Don't touch the next four lines otherwise the screen will
    'be totally screwed.
    
    Me.lstObj(0).Refresh
    Me.lstObj(1).Refresh
    Me.lstObj(0).width = oldWidth(0)
    Me.lstObj(1).width = oldWidth(1)
    
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Set cmd = Nothing
    Exit Sub
SOL_ERR:
    Ehandler Err.Number, Err.Description
    GoTo SOL_END
End Sub
Private Function ObjectIconText(objID As Long, descType As Long) As String
    Dim x   As String
    x = "form"
    If descType = 1 Then
        Select Case objID
            Case 0
                x = "menudefs"
            Case 1
                x = "menus"
            Case 2
                x = "menutopics"
            Case 3
                x = "form"
            Case 4
                x = "report"
            Case 5
                x = "application"
        End Select
    Else
        Select Case objID
            Case 0
                x = "Menu Definitions"
            Case 1
                x = "Menus"
            Case 2
                x = "Menu Topics"
            Case 3
                x = "Forms"
            Case 4
                x = "Reports"
            Case 5
                x = "Applications"
        End Select
    End If
    ObjectIconText = x
End Function
Private Sub LoadGroups()

    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    Dim x           As String
    
    Dim osp         As VB6MousePointer
    
    osp = GetMousePointer
    rsOpen = False
    On Error GoTo LMC_ERR
    SetMousePointer vb6Hourglass
    
    Me.cmbGroups.clear
    rsSQL = "select * from secGroups where disabled=0" & _
        "order by group_name"
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    
    With rs
        Do Until .EOF
            x = ![group_name]
            If ![group_admin] = True Then x = x & ", Administrator"
            x = x & " (" & ![group_id] & ")"
            Me.cmbGroups.AddItem x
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
    
    Dim groupId         As Long
    Dim tko             As Long
    Dim i               As Integer
    Dim j               As Integer
    Dim x               As String
    Dim r               As Long
    Dim oRc             As Long
    Dim osp             As VB6MousePointer
    Dim oIdx            As Integer
    
    osp = GetMousePointer
    rsOpen = False
    On Error GoTo ATO_ERR
    
    groupId = GetIdxPart(Me.cmbGroups)
    rsSQL = "delete from secObjectsGroups " & _
        "where group_id=" & groupId
    
    SetMousePointer vb6Hourglass
    gDB.Execute rsSQL, r
    
    Set rs = New ADODB.Recordset
    rsSQL = "select * from SecObjectsGroups where group_id = -1"
    rs.Open rsSQL, gDB, adOpenDynamic, adLockOptimistic
    rsOpen = True
    r = 0
    oRc = Me.lstObj(1).ListItems.count
    With rs
        For oIdx = Me.lstObj.LBound To Me.lstObj.UBound
            For i = 1 To Me.lstObj(oIdx).ListItems.count
                If Me.lstObj(oIdx).ListItems(i).checked Then
                    tko = GetIdxPart( _
                        Me.lstObj(oIdx).ListItems(i).Text)
                    .AddNew
                    ![obj_id] = tko
                    ![group_id] = groupId
                    .Update
                    r = r + 1
                End If
            Next i
        Next oIdx
    End With
    
    SetMousePointer vb6Normal
    LoadObjectList GetIdxPart(Me.cmbGroups)
    x = "Total objects before update = " & oRc & ", After update = " & r
    MsgBox x, vbInformation, GetAppTitle
    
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
    Dim w       As Long
    Dim j       As Long
    
    On Error Resume Next
    
    w = Me.ScaleWidth / 2
    Me.pBox(0).height = Me.ScaleHeight
    Me.pBox(0).width = Me.ScaleWidth
    Me.cmdClear(0).Top = Me.ScaleHeight - (Me.cmdClear(0).height + 150)
    Me.cmdClear(1).Top = Me.cmdClear(0).Top
    Me.cmdAssign(1).Top = Me.cmdClear(0).Top
    Me.cmdAssign(0).Top = Me.cmdClear(0).Top
    
    h = Me.ScaleHeight - (Me.lblGroup(0).Top + Me.lblGroup(0).height + Me.cmdClear(0).height + 300)
    j = 0
    For i = Me.lstObj.LBound To Me.lstObj.UBound
        Me.lstObj(i).height = h
        Me.lstObj(i).width = w - 300
        Me.lstObj(i).Left = j
        Me.lblGroup(i).Left = j
        j = j + w
    Next i
        
    Me.cmdClear(1).Left = w
    Me.cmdAssign(1).Left = Me.cmdClear(1).Left + Me.cmdClear(1).width + 150

End Sub
