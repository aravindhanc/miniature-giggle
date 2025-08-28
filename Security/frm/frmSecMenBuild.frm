VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmSecMenBuild 
   Caption         =   "Build Menu"
   ClientHeight    =   6165
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8340
   Icon            =   "frmSecMenBuild.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6165
   ScaleWidth      =   8340
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox pBox 
      Align           =   3  'Align Left
      Height          =   6165
      Index           =   0
      Left            =   0
      ScaleHeight     =   6105
      ScaleWidth      =   4065
      TabIndex        =   3
      Top             =   0
      Width           =   4125
      Begin Odyssey.ctlSecObjectList ctlSecObjectList1 
         Height          =   2055
         Left            =   0
         TabIndex        =   11
         Top             =   2880
         Width           =   3975
         _ExtentX        =   7011
         _ExtentY        =   3625
      End
      Begin Odyssey.ctlSecTopicList ctlSecTopicList1 
         Height          =   1215
         Left            =   120
         TabIndex        =   10
         Top             =   1080
         Width           =   3855
         _ExtentX        =   6800
         _ExtentY        =   2143
      End
      Begin Odyssey.ctlSecMenuList ctlSecMenuList1 
         Height          =   975
         Left            =   120
         TabIndex        =   9
         Top             =   120
         Width           =   3855
         _ExtentX        =   6800
         _ExtentY        =   1720
      End
      Begin VB.Frame frameSels 
         Caption         =   "Menu comment text"
         Height          =   615
         Left            =   120
         TabIndex        =   5
         Top             =   5040
         Width           =   3855
         Begin VB.TextBox txtFreeText 
            Height          =   285
            Left            =   120
            TabIndex        =   6
            Top             =   240
            Width           =   3615
         End
      End
      Begin MSComctlLib.Toolbar bBarMenu 
         Height          =   390
         Left            =   120
         TabIndex        =   4
         Top             =   2400
         Width           =   3855
         _ExtentX        =   6800
         _ExtentY        =   688
         ButtonWidth     =   609
         ButtonHeight    =   582
         ImageList       =   "ImageList1"
         _Version        =   393216
         BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
            NumButtons      =   13
            BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "new"
               Object.ToolTipText     =   "New"
            EndProperty
            BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "save"
               Object.ToolTipText     =   "Save"
            EndProperty
            BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "refresh"
               Object.ToolTipText     =   "Refresh"
            EndProperty
            BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "clear"
               Object.ToolTipText     =   "Clear Menu"
            EndProperty
            BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Style           =   3
            EndProperty
            BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "add1sib"
               Object.ToolTipText     =   "Add 1st Sibling"
            EndProperty
            BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "addnsib"
               Object.ToolTipText     =   "Add next Sibling"
            EndProperty
            BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "addlsib"
               Object.ToolTipText     =   "Add Last Sibling"
            EndProperty
            BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "addpsib"
               Object.ToolTipText     =   "Add Previous Sibling"
            EndProperty
            BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Style           =   3
            EndProperty
            BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "addchild"
               Object.ToolTipText     =   "Add Child"
            EndProperty
            BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Style           =   3
            EndProperty
            BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "removenode"
               Object.ToolTipText     =   "Remove Node"
            EndProperty
         EndProperty
      End
   End
   Begin VB.Frame frameImages 
      Height          =   615
      Left            =   3000
      TabIndex        =   1
      Top             =   1680
      Visible         =   0   'False
      Width           =   615
      Begin VB.Image Image1 
         Height          =   375
         Index           =   0
         Left            =   120
         Top             =   240
         Visible         =   0   'False
         Width           =   375
      End
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   3000
      Top             =   1080
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   393216
   End
   Begin VB.PictureBox pBox 
      Height          =   5325
      Index           =   1
      Left            =   4200
      ScaleHeight     =   5265
      ScaleWidth      =   3795
      TabIndex        =   0
      Top             =   0
      Width           =   3855
      Begin VB.ComboBox cmbMenu 
         ForeColor       =   &H00400000&
         Height          =   315
         Left            =   720
         TabIndex        =   7
         Top             =   120
         Width           =   3015
      End
      Begin MSComctlLib.TreeView tvMenu 
         Height          =   4695
         Left            =   120
         TabIndex        =   2
         Top             =   480
         Width           =   3615
         _ExtentX        =   6376
         _ExtentY        =   8281
         _Version        =   393217
         Indentation     =   617
         LabelEdit       =   1
         Style           =   7
         ImageList       =   "ImageList1"
         Appearance      =   0
      End
      Begin VB.Label Label1 
         Caption         =   "Menu"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   8
         Top             =   120
         Width           =   615
      End
   End
End
Attribute VB_Name = "frmSecMenBuild"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Dim objRS           As ADODB.Recordset
Dim mRS             As ADODB.Recordset
Dim mNodeSeq        As Long
Dim mIdx            As Long
Dim current_mIdx    As Long
Dim mnIndex         As Integer  'Holds the index of a Node
Dim mbIndrag        As Boolean  'Flag that signals a Drag Drop operation.
Dim moDragNode      As Object   'Item that is being dragged.
Dim defMenuSelectedImage    As Integer
Dim lastTextItem    As String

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
Private Sub GetIdxDetails( _
                        strOptString As String, _
                        selIdx As Long, _
                        menuString As String)
    Dim l   As Long
    Dim b   As Long
    Dim i   As Long
    Dim x   As String
    
    On Error Resume Next
    
    selIdx = 0
    x = Trim$(strOptString)
    menuString = x
    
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
            selIdx = CLng(mId$(x, b + 1, l - (b + 1)))
            If i < 1 Then i = InStr(1, x, ", Form")
            If i < 1 Then i = InStr(1, x, ", Report")
            If i < 1 Then i = InStr(1, x, ", Module or Application")
            If i < 1 Then i = InStr(1, x, ", Application")
            If i < 1 Then i = InStr(1, x, ", {Undefined}")
            If i < 1 Then i = b - 1 'must be a topic
            If i > 0 Then
                menuString = Trim$(Left$(x, i - 1))
            End If
        End If
    End If
End Sub
Private Sub cmbMenu_Click()
    Dim i       As Long
    i = GetIdxPart(Me.cmbMenu)
    current_mIdx = i
    LoadFromTable i
End Sub
Private Sub Form_Activate()
    If gDBIdx <> 0 Then
        MsgBox "You must be signed onto the LIVE database to run this option.", vbInformation, GetAppTitle
        Unload Me
    End If
End Sub
Private Sub Form_Load()

    Dim i       As Long
    
    On Error Resume Next
    
    Set moDragNode = Nothing
    lastTextItem = ""
    Me.txtFreeText.ToolTipText = ""
    
    Me.ctlSecMenuList1.LoadMenuData = gDB.ConnectionString
    Me.ctlSecTopicList1.LoadMenuData = gDB.ConnectionString
    With Me.ctlSecObjectList1
        .OpenConnection = gDB.ConnectionString
        .SetCtlButtonImages = gGraphicsFolder
        .SetFormObjects = loadBoth
    End With
    LoadObjects
    LoadMenuDefList
    LoadImageList
    
    With Me.bBarMenu
        .Buttons("new").Image = Me.ImageList1.ListImages("icoopenfold").Index
        .Buttons("refresh").Image = Me.ImageList1.ListImages("icorefresh").Index
        .Buttons("save").Image = Me.ImageList1.ListImages("save").Index
        .Buttons("removenode").Image = Me.ImageList1.ListImages("icodelete").Index
        .Buttons("clear").Image = Me.ImageList1.ListImages("icoerase").Index
        .Buttons("addchild").Image = Me.ImageList1.ListImages("icochild").Index
        .Buttons("addpsib").Image = Me.ImageList1.ListImages("undo").Index
        .Buttons("addnsib").Image = Me.ImageList1.ListImages("redo").Index
        .Buttons("add1sib").Image = Me.ImageList1.ListImages("add1sib").Index
        .Buttons("addlsib").Image = Me.ImageList1.ListImages("addlsib").Index
    End With
    
    If Me.cmbMenu.ListCount > 0 Then Me.cmbMenu.ListIndex = 0
    cmbMenu_Click
    ClearItemSelection
    
End Sub
Private Sub LoadObjects()

    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    Dim f           As ADODB.Field
    Dim osp         As VB6MousePointer
    
    osp = GetMousePointer
    rsOpen = False
    On Error GoTo LO_ERR
    
    Set rs = New ADODB.Recordset
    Set objRS = New ADODB.Recordset
    rsSQL = "select * from vw_secObjectView " & _
        "where obj_type=0 order by obj_default_desc"
    SetMousePointer vb6Hourglass
    
    rs.Open rsSQL, gDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    
    With rs
        For Each f In .Fields
            objRS.Fields.Append f.Name, f.Type, f.DefinedSize, adFldMayBeNull
        Next
        objRS.Open
        Do Until .EOF
            objRS.AddNew
            For Each f In .Fields
                objRS.Fields(f.Name).Value = f.Value
            Next
            objRS.Update
            .MoveNext
        Loop
    End With
    
LO_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LO_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LO_END
End Sub
Private Sub LoadMenuDefList()

    Dim iTxt        As String
    Dim osp         As VB6MousePointer
    
    osp = GetMousePointer
    On Error GoTo LMC_ERR
    
    Me.cmbMenu.clear
    With objRS
        .MoveFirst
        Do Until .EOF
            iTxt = ![obj_default_desc] & " (" & ![obj_id] & ")"
            Me.cmbMenu.AddItem iTxt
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
Private Sub LoadImageList()

    Dim pIdx        As Integer
    Dim i           As Integer
    Dim j           As Integer
    Dim li          As ListImage
    
    On Error GoTo LIL_ERR
    
    pIdx = 1
    Me.ImageList1.ListImages.clear
    For Each li In mdiOdyssey.gImageList.ListImages
        Me.ImageList1.ListImages.Add , li.Key, li.Picture
        pIdx = pIdx + 1
    Next
    
LIL_END:
    Exit Sub
LIL_ERR:
    MsgBox Err.Description, vbInformation, "Error: " & Err.Number
    GoTo LIL_END
End Sub
Private Sub Form_Resize()
    Dim tH          As Double
    Dim bH          As Double
    Dim bT          As Long     'Bottom top

    Const cBTop     As Double = 0.62
    
    On Error Resume Next
    
    If Me.height < 6210 Then Me.height = 6210
    If Me.width < 8205 Then Me.width = 8205
    
    With Me.pBox(1)
        .height = Me.ScaleHeight
        .width = Me.ScaleWidth - (Me.pBox(0).width + 50)
        Me.pBox(0).height = .height
        Me.cmbMenu.width = .width - (Me.cmbMenu.Left + 150)
    End With
    With Me.tvMenu
        .Top = Me.cmbMenu.Top + Me.cmbMenu.height + 50
        .height = Me.pBox(1).height - (.Top + 150)
        .width = Me.pBox(1).width - 300
    End With
'   adjust positions of boxes proportionately
'   The only fixed object heights are the bottom frame and bbarmenu
    With Me.frameSels
        .Top = Me.ScaleHeight - (.height + 150)
    End With
    Me.bBarMenu.Top = CLng(CDbl(Me.ScaleHeight) * (1# - cBTop)) + 300
    tH = CLng(CDbl(Me.ScaleHeight) * (1# - cBTop)) + 50
    bH = CLng(CDbl(Me.ScaleHeight)) - (Me.frameSels.height + 300)
    bT = Me.bBarMenu.Top + Me.bBarMenu.height + 50
    With Me.ctlSecObjectList1
        .Top = bT
        .height = bH - (bT - 100)
        .width = Me.pBox(0).width - 150
    End With
    With Me.ctlSecMenuList1
        .height = CLng(CDbl(tH)) * 0.59
        Me.ctlSecTopicList1.height = CLng(CDbl(tH)) * 0.41
        Me.ctlSecTopicList1.Top = .height + .Top + 50
    End With
End Sub
Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    Set objRS = Nothing
    Set mRS = Nothing
End Sub
Private Sub StartDragText(strTxt As String, Data As DataObject, AllowedEffects As Long)
    AllowedEffects = vbDropEffectCopy
    Data.SetData , vbCFText
    Data.SetData , vbCFRTF
    Data.clear
    Data.SetData strTxt, vbCFText
End Sub
Private Sub bBarMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
    ProcessButton Button.Key
End Sub
Private Sub ProcessButton(bKey As String)

    Dim oNodex      As Node
    Dim mTxt        As String
    Dim mResp       As Integer
    Dim sKey        As String
    Dim iIndex      As Integer
    Dim eTxt        As String
    Dim selTxt      As String
    Dim selIdx      As Long
    Dim menuText    As String
    Dim stL         As Long
    Dim img         As Integer
    Dim simg        As Integer
    Dim b           As Boolean
    Dim x           As String
    
    On Error Resume Next
    
    GetItemSelection selTxt, selIdx, menuText
    stL = Len(selTxt)
    img = defMenuImage
    simg = defMenuSelectedImage
    If selIdx = -1 Then
            img = 0
            simg = 0
    Else
        If selIdx > 0 Then
            GetImages selIdx, img, simg
        End If
    End If
    Select Case bKey
        Case "new"
            AddNewMenu
            GoTo PB_END
        Case "clear"    'clear tree
            If Me.tvMenu.Nodes.Count > 0 Then
                mTxt = "Clear menu?"
                mResp = MsgBox(mTxt, vbQuestion + vbYesNo + vbDefaultButton2, GetAppTitle)
                If mResp = vbYes Then
                    Me.tvMenu.Nodes.clear
                    GetIdxDetails Me.cmbMenu, selIdx, menuText
                    sKey = GetNextKey(selIdx)
                    tvMenu.Nodes.Add , tvwLast, sKey, _
                        selTxt, defMenuImage, defMenuSelectedImage
                End If
            End If
            GoTo PB_END
        Case "save" 'save menu tree
            If Me.tvMenu.Nodes.Count > 0 Then SaveToTable
            GoTo PB_END
        Case "refresh"
            LoadObjects
            Me.ctlSecObjectList1.SetFormObjects = loadBoth
            LoadFromTable mIdx
            GoTo PB_END
        Case "removenode"   'remove one
            On Error GoTo PB_ADDL_ERR
            eTxt = "a Remove"
            iIndex = tvMenu.SelectedItem.Index
            tvMenu.Nodes.Remove iIndex
            GoTo PB_END
        Case Else
            If Len(selTxt) < 1 Then
                MsgBox "Please select something to insert in the menu.", vbInformation, GetAppTitle
                GoTo PB_END
            End If
    End Select
    
    If Not gAskAddMenuQuest Then
        b = True
    Else
        mResp = MsgBox("Add " & selTxt & "?", _
            vbYesNo + vbDefaultButton1 + vbQuestion, GetAppTitle)
        If mResp = vbYes Then
            b = True
        Else
            b = False
        End If
        If gAskAddMenuQuestAgain Then
            mResp = MsgBox("Ask this question each time you add an item?", _
                vbYesNo + vbDefaultButton2 + vbQuestion, GetAppTitle)
            If mResp = vbNo Then gAskAddMenuQuest = False
            gAskAddMenuQuestAgain = False
        End If
    End If
    
    If b Then
        Select Case bKey
            Case "add1sib"  'add 1st sibling
                eTxt = "an Add First"
                sKey = GetNextKey(current_mIdx)
                On Error GoTo PB_ADDL_ERR
                iIndex = tvMenu.SelectedItem.Index
                tvMenu.Nodes.Add iIndex, tvwFirst, _
                            sKey, selTxt, img, simg
                ClearItemSelection
            Case "addlsib"  'Add last sibling
                sKey = GetNextKey(current_mIdx)
                On Error GoTo PB_ADDL_ERR
                tvMenu.Nodes.Add tvMenu.SelectedItem.Index, _
                    tvwLast, sKey, selTxt, img, simg
                ClearItemSelection
            Case "addnsib"  'add next sibling
                eTxt = "an Add Next"
                sKey = GetNextKey(current_mIdx)
                On Error GoTo PB_ADDL_ERR
                iIndex = tvMenu.SelectedItem.Index
                tvMenu.Nodes.Add iIndex, tvwNext, _
                        sKey, selTxt, img, simg
                ClearItemSelection
            Case "addpsib"  'add previous sibling
                eTxt = "an Add Previous"
                sKey = GetNextKey(current_mIdx)
                On Error GoTo PB_ADDL_ERR
                iIndex = tvMenu.SelectedItem.Index
                tvMenu.Nodes.Add iIndex, tvwPrevious, _
                    sKey, selTxt, img, simg
                ClearItemSelection
            Case "addchild" 'add child node
                eTxt = "an add Child"
                sKey = GetNextKey(current_mIdx)
                On Error GoTo PB_ADDL_ERR
                iIndex = tvMenu.SelectedItem.Index
                Set oNodex = tvMenu.Nodes.Add(iIndex, _
                    tvwChild, sKey, selTxt, img, simg)
                oNodex.EnsureVisible
                ClearItemSelection
        End Select
    End If
    
PB_END:
    Exit Sub
PB_MSG:
    AddLastNodeMsg eTxt
    GoTo PB_END
PB_ERR:
    Ehandler Err.Number, Err.Description
    GoTo PB_END
PB_ADDL_ERR:
    If Err = 91 Then
        On Error GoTo PB_ERR
    'add a root node in the last postion because no other node is selected.
        tvMenu.Nodes.Add , tvwLast, sKey, selTxt, img, simg
        ClearItemSelection
    Else
        Ehandler Err.Number, Err.Description
    End If
    GoTo PB_END
End Sub
Private Sub AddNewMenu()
    
    Dim rs          As ADODB.Recordset
    Dim rsSQL       As String
    Dim rsOpen      As Boolean

    Dim mTxt        As String
    Dim enab        As Integer
    Dim mId         As Long
    
    Dim x           As String
    Dim i           As Integer
    Dim f           As Boolean
    Dim selTxt      As String
    Dim selIdx      As Long
    Dim mResp       As Integer
    Dim osp         As VB6MousePointer
    Dim cIB         As New clsInputBox
    Dim m           As VbMsgBoxResult
    
    mTxt = ""
    osp = GetMousePointer
    rsOpen = False
    On Error GoTo ANM_ERR
    
ANM_ENTER:
    With cIB
        .boxCaption = "Create new menu definition"
        .boxPromptText = "New menu defintion name"
        .boxDataType = ibxText
        .ShowDataTypeDescription = False
        .InputBoxValue "", mTxt, m
        If m = vbCancel Then GoTo ANM_END
    End With
    If CalcLen(mTxt) < 1 Then GoTo ANM_END
    
    Set rs = New ADODB.Recordset
    rsSQL = "select * from secObjects " & _
        "where obj_type=0 and obj_default_desc='" & mTxt & "'"
    rs.Open rsSQL, gDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    If Not rs.EOF Then
        MsgBox "A menu already exists with this name.", vbInformation, GetAppTitle
        GoTo ANM_ENTER
    End If
    rs.Close
    rsOpen = False
    
    x = "Click 'Yes' to create " & mTxt & " as an active menu," & vbCrLf & _
        "         'No' to create as an inactive menu, or" & vbCrLf & _
        "         'Cancel' to quit"
    mResp = MsgBox(x, vbYesNoCancel + vbDefaultButton1 + vbQuestion, GetAppTitle)
    If mResp = vbCancel Then GoTo ANM_END
    If mResp = vbYes Then
        enab = 0
    Else
        enab = 1
    End If
    
    rsSQL = "select * from secObjects where obj_id=-1"
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gDB, adOpenDynamic, adLockOptimistic
    rsOpen = True
    With rs
        .AddNew
        ![obj_type] = 0
        ![obj_default_desc] = mTxt
        ![disabled] = enab
        .Update
        mId = ![obj_id]
        .Close
        rsOpen = False
    End With

    i = 0
    f = False
    With Me.cmbMenu
        Do Until f Or i > .ListCount - 1
            GetIdxDetails .List(i), selIdx, selTxt
            If selTxt = mTxt Then
                f = True
                .ListIndex = i
                current_mIdx = selIdx
                tvMenu.Nodes.Add , tvwLast, GetNextKey(current_mIdx), _
                    selTxt, defMenuImage, defMenuSelectedImage
            Else
                i = i + 1
            End If
        Loop
    End With
    
ANM_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
ANM_ERR:
    Ehandler Err.Number, Err.Description
    GoTo ANM_END
End Sub
Private Sub GetImages(selIdx As Long, _
            img As Integer, simg As Integer)

    Dim rs      As ADODB.Recordset
    Dim rsOpen  As Boolean
    Dim rsSQL   As String
    
    rsOpen = False
    On Error Resume Next
    rsSQL = "select obj_image,obj_selectedimage " & _
            "from secObjects where obj_id=" & selIdx
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gDB, adOpenForwardOnly, adLockReadOnly
    With rs
        If Not .EOF Then
            img = ![obj_image]
            simg = ![obj_selectedimage]
        End If
        .Close
    End With
    Set rs = Nothing
End Sub
Private Sub GetItemSelection( _
                            selTxt As String, _
                            selIdx As Long, _
                            menuText As String)
    Dim x       As String
    Dim f       As Boolean
    Dim i       As Integer
    
    x = ""
    selTxt = ""
    selIdx = 0
    f = False
    
    With Me.ctlSecMenuList1
        If .SelectedItemIndex > -1 Then
            x = .SelectedItemText
            GetIdxDetails x, selIdx, menuText
            f = True
        End If
    End With
    If Not f Then
        With Me.ctlSecTopicList1
            If .SelectedItemIndex > -1 Then
                x = .SelectedItemText
                GetIdxDetails x, selIdx, menuText
                f = True
            End If
        End With
    End If
    If Not f Then
        With Me.ctlSecObjectList1
            If .SelectedItemIndex > -1 Then
                x = .SelectedItemText
                GetIdxDetails x, selIdx, menuText
                f = True
            End If
        End With
    End If
    If Not f Then
        If CalcLen(Me.txtFreeText) > 0 Then
            f = True
            x = Me.txtFreeText
            selIdx = -1
        End If
    End If
    selTxt = x
End Sub
Private Sub ClearItemSelection()
    Dim x       As String
    Dim f       As Boolean
    Dim i       As Integer
    x = ""
    f = False
    With Me.ctlSecMenuList1
        If .SelectedItemIndex > -1 Then
            .ClearSelectedItem = .SelectedItemIndex
            f = True
        End If
    End With
    If Not f Then
        With Me.ctlSecTopicList1
            If .SelectedItemIndex > -1 Then
                .ClearSelectedItem = .SelectedItemIndex
                f = True
            End If
        End With
    End If
    If Not f Then
        With Me.ctlSecObjectList1
            If .SelectedItemIndex > -1 Then
                .ClearSelectedItem = .SelectedItemIndex
                f = True
            End If
        End With
    End If
    If Not f Then
        If CalcLen(Me.txtFreeText) > 0 Then
            f = True
            lastTextItem = Me.txtFreeText
            Me.txtFreeText.ToolTipText = "Double click to retrieve: " & lastTextItem
            Me.txtFreeText = ""
        End If
    End If
End Sub
'======================================================
'======================================================

Private Sub tvMenu_DblClick()
    Dim l   As Long
    Dim x   As String
    Dim v   As String
    Dim cIB As New clsInputBox
    Dim m   As VbMsgBoxResult
    
    On Error Resume Next
    
    x = Me.tvMenu.SelectedItem.Text
    l = GetIdxPart(x)
    If l = 0 Then 'must be text
        With cIB
            .boxCaption = "Edit Free Text Menu Node"
            .boxPromptText = "New free text value:"
            .boxDataType = ibxText
            .ShowDataTypeDescription = False
            .InputBoxValue x, v, m
        End With
        If m <> vbCancel Then
            If Len(v) > 0 Then
                Me.tvMenu.SelectedItem.Text = v
            End If
        End If
    End If
End Sub
Private Sub tvMenu_DragDrop(Source As Control, x As Single, Y As Single)
    Const CircularError     As Long = 35614
   ' If user didn't move mouse or released it over an invalid area.
    If tvMenu.DropHighlight Is Nothing Then
        mbIndrag = False
        Exit Sub
    Else
        ' Set dragged node's parent property to the target node.
        On Error GoTo checkerror ' To prevent circular errors.
        Set moDragNode.Parent = tvMenu.DropHighlight
        ' Release the DropHighlight reference.
        Set tvMenu.DropHighlight = Nothing
        mbIndrag = False
        Set moDragNode = Nothing
        Exit Sub ' Exit if no errors occured.
    End If
 
checkerror:
    ' Define constants to represent Visual Basic errors code.
    If Err.Number = CircularError Then
        Dim Msg As String
        Msg = "A node can't be made a child of its own children."
' Display the message box with an exclamation mark icon
        ' and with OK and Cancel buttons.
        If MsgBox(Msg, vbExclamation & vbOKCancel, GetAppTitle) = vbOK Then
            ' Release the DropHighlight reference.
            mbIndrag = False
            Set tvMenu.DropHighlight = Nothing
            Exit Sub
        End If
    End If
End Sub
Private Sub tvMenu_DragOver(Source As Control, x As Single, Y As Single, state As Integer)
    If mbIndrag = True Then
        ' Set DropHighlight to the mouse's coordinates.
        Set tvMenu.DropHighlight = tvMenu.HitTest(x, Y)
    End If
End Sub
Private Sub tvMenu_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
    Set tvMenu.DropHighlight = tvMenu.HitTest(x, Y)
    'Make sure we are over a Node
    If Not tvMenu.DropHighlight Is Nothing Then
        'Set the Node we are on to be the selected Node
        'if we don't do this it will not be the selected node
        'until we finish clicking on the Node
        tvMenu.SelectedItem = tvMenu.HitTest(x, Y)
        Set moDragNode = tvMenu.SelectedItem ' Set the item being dragged.
    End If
    Set tvMenu.DropHighlight = Nothing
End Sub
Private Sub tvMenu_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
    On Error Resume Next
    If Button = vbLeftButton Then ' Signal a Drag operation.
        mbIndrag = True ' Set the flag to true.
        ' Set the drag icon with the CreateDragImage method.
        tvMenu.DragIcon = tvMenu.SelectedItem.CreateDragImage
        tvMenu.Drag vbBeginDrag ' Drag operation.
    End If
End Sub


Private Sub AddLastNodeMsg(mTxt As String)
    Dim x As String
    x = "You must select a Node to do " & mTxt & vbCrLf _
       & "If the menu is empty us Add Last to create the first node"
    MsgBox x, vbInformation, GetAppTitle
End Sub
Private Sub GetFirstParent()
    Dim i As Integer
    Dim nTmp As Integer
    
    On Error GoTo myerr
    
    For i = 1 To tvMenu.Nodes.Count
        'This will give an error if there is no parent
        nTmp = tvMenu.Nodes(i).Parent.Index
    Next
    Exit Sub
    
myerr:
    mnIndex = i
    Exit Sub
End Sub
Private Function GetNextKey(menuId As Long) As String
    Dim sNewKey         As String
    Dim iHold           As Long
    Dim j               As Long
    Dim i               As Integer
    Dim mTxt            As String
    
    On Error GoTo myerr
    If menuId = 0 Then
        mTxt = GetIdxPart(Me.cmbMenu) & "_"
    Else
        mTxt = menuId & "_"
    End If
    'The next line will return error #35600 if there are no Nodes in the TreeView
    iHold = GetKeyValue(tvMenu.Nodes(1).Key)
    For i = 1 To tvMenu.Nodes.Count
        j = GetKeyValue(tvMenu.Nodes(i).Key)
        If j > iHold Then iHold = j
    Next
    iHold = iHold + 1
    sNewKey = Format(iHold, "000000") & "_"
    GetNextKey = mTxt & sNewKey
    Exit Function
myerr:
    'Because the TreeView is empty return a 1 for the key of the first Node
    GetNextKey = mTxt & "000001_"
    Exit Function
End Function
Private Function GetKeyValue(strKey As String) As Long
    
    Dim i   As Long
    Dim l   As Long
    Dim p   As Long
    Dim v   As Integer
    
    v = 0
    l = Len(strKey)
    i = l - 1
    p = 0
    Do Until p > 0 Or i < 1
        If mId$(strKey, i, 1) = "_" Then
            p = i
        Else
            i = i - 1
        End If
    Loop
    If p > 0 Then
        v = CLng(Val(mId$(strKey, p + 1, l - (p + 1))))
    End If
    GetKeyValue = v
End Function
Private Sub LoadFromTable(lngMenuDefID)
    
    Dim oNodex          As Node
    Dim cmd             As ADODB.Command
    Dim nImage          As Integer
    Dim nSelectedImage  As Integer
    Dim i               As Integer
    Dim sTableNames     As String
    Dim txtSQL          As String
    
    If Me.ImageList1.ListImages.Count < 1 Then GoTo LFT_END
    
    txtSQL = "usp_secLoadMenuDef"
    tvMenu.Nodes.clear
    Set cmd = SetSQLStoredProc(txtSQL, gDB, "@menuDefID", lngMenuDefID)
    Set mRS = cmd.Execute
    
    With mRS
        If .EOF Then
            'GetIdxDetails CStr(Me.cmbMenu), selIdx, menuText
            tvMenu.Nodes.Add , tvwLast, _
                    GetNextKey(current_mIdx), _
                    Me.cmbMenu, _
                    defMenuImage, defMenuSelectedImage
        End If
        Do Until .EOF
            nImage = mRS.Fields("obj_image")
            nSelectedImage = mRS.Fields("obj_selectedimage")
            nImage = minmaxImage(nImage)
            nSelectedImage = minmaxImage(nImage)
            If Trim$(mRS.Fields("m_parent")) = Format(lngMenuDefID, "000000") & "_000000_" Then
                Set oNodex = _
                    tvMenu.Nodes.Add(, 1, _
                        Trim$(mRS.Fields("m_key")), _
                        Trim$(mRS.Fields("m_edittext")), _
                        nImage, nSelectedImage)
            Else 'All child nodes will have the parent key stored in the parent field
                Set oNodex = _
                    tvMenu.Nodes.Add( _
                        Trim$(mRS.Fields("m_parent")), _
                        tvwChild, _
                        Trim$(mRS.Fields("m_key")), _
                        Trim$(mRS.Fields("m_edittext")), _
                        nImage, nSelectedImage)
                oNodex.EnsureVisible
            End If
            .MoveNext
        Loop
        .Close
    End With
LFT_END:
    Set mRS = Nothing
    Set cmd = Nothing
    mbIndrag = False
End Sub
Private Function minmaxImage(intImg As Integer) As Integer
    Dim i   As Integer
    i = intImg
    If intImg > Me.ImageList1.ListImages.Count Then
        i = defMenuImage
    Else
        If intImg < 1 Then
            i = defMenuImage
        End If
    End If
    minmaxImage = i
End Function
Private Sub SaveToTable()

    Dim rsSQL       As String
    Dim rsOpen      As Boolean
    Dim osp         As VB6MousePointer
    
    
    On Error GoTo STT_ERR
    rsOpen = False
    osp = GetMousePointer
    
    SetMousePointer vb6Hourglass

    mIdx = GetIdxPart(Me.cmbMenu)
    rsSQL = "delete from secMenuItems where menu_def_id=" & mIdx
    gDB.Execute rsSQL
    rsSQL = "select * from secMenuItems where menu_def_id=-1"
    Set mRS = New ADODB.Recordset
    mRS.Open rsSQL, gDB, adOpenDynamic, adLockOptimistic
    rsOpen = True
    WriteToTable
    
STT_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        mRS.Close
    End If
    Set mRS = Nothing
    Exit Sub
STT_ERR:
    Ehandler Err.Number, Err.Description, "Error saving menu."
    GoTo STT_END
End Sub
Private Sub WriteToTable()

    Dim i           As Integer
    Dim iTmp        As Integer
    Dim iIndex      As Integer
    Dim selTxt      As String
    Dim selIdx      As Long
    Dim menuString  As String
    
    GetFirstParent
    
    iIndex = tvMenu.Nodes(mnIndex).FirstSibling.Index
    iTmp = iIndex
    mNodeSeq = 0
    With mRS
        .AddNew
        .Fields("menu_def_id") = mIdx
        .Fields("m_parent") = Format(mIdx, "000000") & "_000000_" 'this is a root node
        .Fields("m_key") = tvMenu.Nodes(iIndex).Key
        GetIdxDetails tvMenu.Nodes(iIndex).Text, selIdx, menuString
        .Fields("m_text") = menuString
        .Fields("m_edittext") = tvMenu.Nodes(iIndex).Text
        .Fields("m_image") = tvMenu.Nodes(iIndex).Image
        .Fields("m_selectedimage") = tvMenu.Nodes(iIndex).SelectedImage
        .Fields("obj_id") = selIdx
        .Fields("m_node_seq") = mNodeSeq
        mNodeSeq = mNodeSeq + 1
        .Update
    End With
    If tvMenu.Nodes(iIndex).children > 0 Then
        WriteChild iIndex
    End If
    
    While iIndex <> tvMenu.Nodes(iTmp).LastSibling.Index
        With mRS
            .AddNew
            .Fields("menu_def_id") = mIdx
            .Fields("m_parent") = Format(mIdx, "000000") & "_000000_" 'this is a root node
            .Fields("m_key") = tvMenu.Nodes(iIndex).Next.Key
            GetIdxDetails tvMenu.Nodes(iIndex).Next.Text, selIdx, menuString
            .Fields("m_text") = menuString
            .Fields("m_edittext") = tvMenu.Nodes(iIndex).Next.Text
            .Fields("m_image") = tvMenu.Nodes(iIndex).Next.Image
            .Fields("m_selectedimage") = tvMenu.Nodes(iIndex).Next.SelectedImage
            .Fields("obj_id") = selIdx
            .Fields("m_node_seq") = mNodeSeq
            mNodeSeq = mNodeSeq + 1
            .Update
        End With
        If tvMenu.Nodes(iIndex).Next.children > 0 Then
            WriteChild tvMenu.Nodes(iIndex).Next.Index
        End If
        iIndex = tvMenu.Nodes(iIndex).Next.Index
    Wend
    
End Sub
Private Sub WriteChild(ByVal iNodeIndex As Integer)

    Dim i           As Integer
    Dim iTempIndex  As Integer
    Dim selTxt      As String
    Dim selIdx      As Long
    Dim menuString  As String
    
    iTempIndex = tvMenu.Nodes(iNodeIndex).Child.FirstSibling.Index
    For i = 1 To tvMenu.Nodes(iNodeIndex).children
        With mRS
            .AddNew
            .Fields("menu_def_id") = mIdx
            .Fields("m_parent") = tvMenu.Nodes(iTempIndex).Parent.Key
            .Fields("m_key") = tvMenu.Nodes(iTempIndex).Key
            GetIdxDetails tvMenu.Nodes(iTempIndex).Text, selIdx, menuString
            .Fields("m_text") = menuString
            .Fields("m_edittext") = tvMenu.Nodes(iTempIndex).Text
            .Fields("m_image") = tvMenu.Nodes(iTempIndex).Image
            .Fields("m_selectedimage") = tvMenu.Nodes(iTempIndex).SelectedImage
             .Fields("obj_id") = selIdx
            .Fields("m_node_seq") = mNodeSeq
            mNodeSeq = mNodeSeq + 1
            .Update
        End With
        If tvMenu.Nodes(iTempIndex).children > 0 Then
            WriteChild (iTempIndex)
        End If
        If i <> tvMenu.Nodes(iNodeIndex).children Then
            iTempIndex = tvMenu.Nodes(iTempIndex).Next.Index
        End If
    Next i
End Sub
Private Sub txtFreeText_DblClick()
    If CalcLen(lastTextItem) > 0 Then Me.txtFreeText = lastTextItem
End Sub
