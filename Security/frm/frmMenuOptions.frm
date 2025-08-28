VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmMenuOptions 
   Caption         =   "Test a Menu"
   ClientHeight    =   5715
   ClientLeft      =   9225
   ClientTop       =   735
   ClientWidth     =   6855
   Icon            =   "frmMenuOptions.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   5715
   ScaleWidth      =   6855
   Begin VB.PictureBox Picture1 
      Align           =   1  'Align Top
      Height          =   495
      Left            =   0
      ScaleHeight     =   435
      ScaleWidth      =   6795
      TabIndex        =   0
      Top             =   0
      Width           =   6855
      Begin VB.ComboBox cmbMenu 
         ForeColor       =   &H00400000&
         Height          =   315
         Left            =   1200
         TabIndex        =   4
         Top             =   0
         Width           =   2415
      End
      Begin VB.CommandButton cmdTVCollapse 
         Height          =   375
         Left            =   360
         Picture         =   "frmMenuOptions.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Collapse all nodes"
         Top             =   0
         Width           =   375
      End
      Begin VB.CommandButton cmdTVExpand 
         Height          =   375
         Left            =   0
         Picture         =   "frmMenuOptions.frx":0544
         Style           =   1  'Graphical
         TabIndex        =   2
         ToolTipText     =   "Expand all nodes"
         Top             =   0
         Width           =   375
      End
      Begin VB.CommandButton cmdTVRefresh 
         Height          =   375
         Left            =   720
         Picture         =   "frmMenuOptions.frx":0A76
         Style           =   1  'Graphical
         TabIndex        =   1
         ToolTipText     =   "Refresh tree"
         Top             =   0
         Width           =   375
      End
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   3720
      Top             =   0
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   13
      ImageHeight     =   13
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   4
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMenuOptions.frx":0BC0
            Key             =   "check"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMenuOptions.frx":0C1E
            Key             =   "closed"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMenuOptions.frx":0C7C
            Key             =   "open"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMenuOptions.frx":0CDA
            Key             =   "document"
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.TreeView tvMenu 
      Height          =   4815
      Left            =   0
      TabIndex        =   5
      Top             =   600
      Width           =   3615
      _ExtentX        =   6376
      _ExtentY        =   8493
      _Version        =   393217
      Indentation     =   661
      Style           =   7
      ImageList       =   "ImageList1"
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
   End
End
Attribute VB_Name = "frmMenuOptions"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const cMinw As Long = 4980

Private Sub cmbMenu_Click()
    Dim i   As Long
    i = GetIdxPart(Me.cmbMenu)
    gSelected_MenuDef = i
    LoadTV
End Sub
Private Sub cmdTVCollapse_Click()
    ExpandAll False
End Sub
Private Sub cmdTVExpand_Click()
    ExpandAll True
End Sub
Private Sub cmdTVRefresh_Click()
    LoadTV
End Sub
Private Sub Form_Load()
    If Me.width < cMinw Then Me.width = cMinw
    LoadImageList
    LoadMenuList
    LoadTV
End Sub
Private Sub Form_Resize()
    On Error Resume Next
    Me.cmbMenu.width = Me.ScaleWidth - (Me.cmdTVRefresh.Left + Me.cmdTVRefresh.width + 150)
    With Me.tvMenu
        .height = Me.height - (Me.Picture1.height + 600)
        .width = Me.width - 150
    End With
End Sub
Private Sub TreeView1_NodeClick(ByVal Node As MSComctlLib.Node)
    If (Len(Node.Key)) > 0 Then
        MsgBox "RunMenuOption: " & CStr(Node.Key)
    Else
        Me.Caption = ""
    End If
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
        Me.ImageList1.ListImages.Add pIdx, li.Key, li.Picture
        pIdx = pIdx + 1
    Next
    
LIL_END:
    Exit Sub
LIL_ERR:
    MsgBox Err.Description, vbInformation, "Error: " & Err.Number
    GoTo LIL_END
End Sub
Public Sub GetCheckedItem(lastItem As Long, ItemKey As String, itemText As String)
    Dim i           As Long
    Dim ist         As Long
    ItemKey = ""
    ist = lastItem + 1
    lastItem = -1
    With Me.tvMenu
        For i = ist To .Nodes.count
            If .Nodes(i).checked Then
                ItemKey = .Nodes(i).Key
                itemText = .Nodes(i).Text
                lastItem = i
                Exit For
            End If
        Next i
    End With
End Sub
Private Sub LoadTV()
    
    Dim rs              As ADODB.Recordset
    Dim rsSQL           As String
    Dim cmd             As ADODB.Command
    Dim rsOpen          As Boolean
    
    Dim oNodex          As Node
    Dim nImage          As Integer
    Dim nSelectedImage  As Integer
    Dim mIdx            As Integer
    Dim i               As Integer
    Dim sTableNames     As String
    Dim osp             As VB6MousePointer
    Dim mK              As String
    
    rsOpen = False
    osp = GetMousePointer
    On Error GoTo LTV_ERR
    
    If Me.ImageList1.ListImages.count < 1 Then GoTo LTV_END
    'XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX
    rsSQL = "usp_secLoadMenu"
    tvMenu.Nodes.clear
    SetMousePointer vb6Hourglass
    
    Set cmd = SetSQLStoredProc(rsSQL, gDB, _
            "@usrUID", secLogonUsrUID, _
            "@defID", gSelected_MenuDef)
    Set rs = cmd.Execute
    rsOpen = True
    With rs
        Do Until .EOF
            mIdx = CInt(.Fields("menu_def_id").Value)
            nImage = intNullToZero(.Fields("m_image"))
            nSelectedImage = intNullToZero(.Fields("m_selectedimage"))
            nImage = minmaxImage(nImage)
            nSelectedImage = minmaxImage(nImage)
            If Trim$(rs.Fields("m_parent")) = Format(mIdx, "000000") & "_000000_" Then
                Set oNodex = _
                    tvMenu.Nodes.Add(, 1, _
                        Trim$(.Fields("m_key")), _
                        Trim$(.Fields("m_text")), _
                        nImage, nSelectedImage)
                oNodex.Tag = oNodex.Index & ":" & intNullToZero(![obj_type]) & ":" & intNullToZero(![obj_id])
            Else 'All child nodes will have the parent key stored in the parent field
                Set oNodex = _
                    tvMenu.Nodes.Add( _
                        Trim$(.Fields("m_parent")), _
                        tvwChild, _
                        Trim$(.Fields("m_key")), _
                        Trim$(.Fields("m_text")), _
                        nImage, nSelectedImage)
                oNodex.Tag = oNodex.Index & ":" & intNullToZero(![obj_type]) & ":" & intNullToZero(![obj_id])
                oNodex.EnsureVisible
            End If
            .MoveNext
        Loop
        .Close
    End With
   
LTV_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LTV_ERR:
    Ehandler Err.Number, Err.Description, "Error loading menu tree."
    GoTo LTV_END
End Sub
Private Function minmaxImage(intImg As Integer) As Integer
    Dim i   As Integer
    i = intImg
    If intImg > Me.ImageList1.ListImages.count Then
        i = defMenuImage
    Else
        If intImg < 1 Then
            i = defMenuImage
        End If
    End If
    minmaxImage = i
End Function
Private Sub tvMenu_NodeClick(ByVal Node As MSComctlLib.Node)
    
    Dim kIdx    As Long
    Dim kid     As Long
    Dim ktyp    As Long
    
    UnpackNodeTag Node.Tag, kIdx, ktyp, kid
    If kid > 0 And ktyp > 2 Then
        RunMenuOption kid
    End If

End Sub
Private Sub ExpandAll(onOrOff As Boolean)
    Dim i       As Long
    With Me.tvMenu
        For i = 1 To .Nodes.count
            .Nodes(i).Expanded = onOrOff
        Next i
    End With
End Sub
Private Sub ExpandSelectedNodes(onOrOff As Boolean)
    Dim i       As Long
    With Me.tvMenu
        For i = 1 To .Nodes.count
            If .Nodes(i).checked Then .Nodes(i).Expanded = onOrOff
        Next i
    End With
End Sub
Private Sub LoadMenuList()

    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    Dim z           As Integer
    Dim osp         As VB6MousePointer
    
    osp = GetMousePointer
    rsOpen = False
    On Error GoTo LMC_ERR
    
    Me.cmbMenu.clear
    SetMousePointer vb6Hourglass
    rsSQL = "select * from secObjects " & _
        "where obj_type=0 order by obj_default_desc"
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    
    z = 0
    With rs
        Do Until .EOF
            Me.cmbMenu.AddItem ![obj_default_desc] & _
                    " (" & ![obj_id] & ")"
            If ![obj_id] = gSelected_MenuDef Then
                z = Me.cmbMenu.ListCount - 1
            End If
            .MoveNext
        Loop
    End With
    If Me.cmbMenu.ListCount > 0 Then
        If z > 0 Then
            Me.cmbMenu.ListIndex = z
        Else
            Me.cmbMenu.ListIndex = 0
        End If
    End If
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

