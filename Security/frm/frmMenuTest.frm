VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmMenuTest 
   Caption         =   "Test Display a Menu"
   ClientHeight    =   5475
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7140
   Icon            =   "frmMenuTest.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   5475
   ScaleWidth      =   7140
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtAccess 
      Appearance      =   0  'Flat
      BackColor       =   &H0000FFFF&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   375
      Left            =   2160
      TabIndex        =   8
      Top             =   840
      Visible         =   0   'False
      Width           =   3615
   End
   Begin VB.ComboBox cmbInDB 
      Height          =   315
      Left            =   2040
      TabIndex        =   6
      Top             =   480
      Width           =   1575
   End
   Begin VB.ComboBox cmbLike 
      Height          =   315
      Left            =   1200
      TabIndex        =   0
      Text            =   "Combo1"
      Top             =   120
      Width           =   615
   End
   Begin VB.CommandButton cmdExpand 
      Caption         =   "Collapse"
      Height          =   375
      Index           =   1
      Left            =   6120
      TabIndex        =   3
      Top             =   120
      Width           =   855
   End
   Begin VB.CommandButton cmdExpand 
      Caption         =   "Expand"
      Height          =   375
      Index           =   0
      Left            =   5160
      TabIndex        =   2
      Top             =   120
      Width           =   855
   End
   Begin VB.ComboBox cmbUser 
      Height          =   315
      Left            =   2040
      TabIndex        =   1
      Text            =   "Combo1"
      Top             =   120
      Width           =   2895
   End
   Begin MSComctlLib.ImageList gImageList 
      Left            =   0
      Top             =   1800
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   393216
   End
   Begin MSComctlLib.TreeView tvMenu 
      Height          =   4335
      Left            =   0
      TabIndex        =   4
      Top             =   960
      Width           =   6975
      _ExtentX        =   12303
      _ExtentY        =   7646
      _Version        =   393217
      Indentation     =   616
      LabelEdit       =   1
      LineStyle       =   1
      Style           =   7
      ImageList       =   "gImageList"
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
   Begin VB.Label Label1 
      Caption         =   "In Database"
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   7
      Top             =   480
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "User Like"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   5
      Top             =   120
      Width           =   855
   End
End
Attribute VB_Name = "frmMenuTest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmbInDB_Click()
    If Me.cmbUser.ListIndex > -1 Then
        LoadTV Me.cmbUser.ItemData(Me.cmbUser.ListIndex)
    End If
End Sub
Private Sub cmbLike_Click()
    LoadUsers
End Sub
Private Sub cmbUser_Click()
    If Me.cmbUser.ListIndex > -1 Then
        LoadTV Me.cmbUser.ItemData(Me.cmbUser.ListIndex)
    End If
End Sub
Private Sub cmdExpand_Click(Index As Integer)
    If Index = 0 Then
        ExpandAll True
    Else
        ExpandAll False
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
Private Sub Form_Load()
    Dim i As Integer
    Me.cmbUser.clear
    With Me.cmbLike
        .clear
        For i = 1 To 26
            .AddItem Chr$(i + 64)
        Next i
    End With
    With Me.cmbInDB
        .clear
        .AddItem "All"
        .AddItem "Odyssey"
        .AddItem "Warehouse"
        .ListIndex = 0
    End With
    LoadGlobalImages Me.gImageList
End Sub
Private Sub LoadUsers()
    Dim X   As String
    Me.cmbUser.clear
    X = "select usr_Uid, " & _
        "usr_id + ' (' + ltrim(rtrim(cast(usr_uid as varchar(6)))) + ')' as usr " & _
        "from users where last_name like '" & FixQuote(Me.cmbLike) & _
        "%' order by last_name"
    Call LoadBox(cmbUser, X, 0)
End Sub
Private Sub LoadTV(usrID As Long)
    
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
    Dim b(0 To 2)       As Boolean
    
    rsOpen = False
    osp = GetMousePointer
    On Error GoTo LTV_ERR
    
    If Me.gImageList.ListImages.count < 1 Then GoTo LTV_END
    
    tvMenu.Nodes.clear
    SetMousePointer vb6Hourglass
    rsSQL = "usp_secLoadMenu"
    If 1 = 1 Then
        Set cmd = SetSQLStoredProc(rsSQL, gDB, _
            "@usrUID", usrID, _
            "@defID", -1)
    Else
        Set cmd = SetSQLStoredProc(rsSQL, gDB, _
            "@usrUID", usrID, _
            "@svrMode", Me.cmbInDB.ListIndex, _
            "@defID", -1)
    End If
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
            End If
            .MoveNext
        Loop
        .Close
        rsOpen = False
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
    If Err.Number = 35601 Or Err.Number = 91 Then
        Resume Next
    Else
        Ehandler Err.Number, Err.Description, "Error loading menu tree."
    End If
    GoTo LTV_END
End Sub
Private Function minmaxImage(intImg As Integer) As Integer
    Dim i   As Integer
    i = intImg
    If intImg > Me.gImageList.ListImages.count Then
        i = defMenuImage
    Else
        If intImg < 1 Then
            i = defMenuImage
        End If
    End If
    minmaxImage = i
End Function
Private Sub Form_Resize()
    On Error Resume Next
    With Me.tvMenu
        .height = Me.height - (.Top + 450)
        .width = Me.width - 150
    End With
End Sub
Private Sub tvMenu_MouseMove(Button As Integer, Shift As Integer, X As Single, y As Single)
    Me.txtAccess.Visible = False
End Sub
Private Sub tvMenu_MouseUp(Button As Integer, Shift As Integer, X As Single, y As Single)
    With Me.txtAccess
        If Len(Me.txtAccess) > 0 Then
            .Left = X + Me.tvMenu.Left
            Me.FontBold = True
            .width = TextWidth(Me.txtAccess.Text)
            .height = TextHeight(Me.txtAccess.Text)
            Me.FontBold = False
            If Me.tvMenu.Top + y + .height > Me.tvMenu.Top + Me.tvMenu.height Then
                .Top = Me.tvMenu.Top + y - .height + 100
            Else
                .Top = Me.tvMenu.Top + y
            End If
            .Visible = True
        End If
    End With
End Sub
Private Sub tvMenu_NodeClick(ByVal Node As MSComctlLib.Node)
    
    Dim kIdx                As Long
    Dim kid                 As Long
    Dim ktyp                As Long
    Dim usrID               As Long
    Dim rs                  As ADODB.Recordset
    Dim cmd                 As ADODB.Command
    Dim rsOpen              As Boolean
    Dim smp                 As VB6MousePointer
    Dim priv_read           As Boolean
    Dim priv_modify         As Boolean
    Dim priv_delete         As Boolean
    Dim X                   As String
    
    smp = GetMousePointer
    Me.txtAccess.Visible = False
    Me.txtAccess = ""
    On Error GoTo OO_END
    
    rsOpen = False
    priv_modify = False
    priv_read = False
    priv_delete = False
    usrID = CLng(Me.cmbUser.ItemData(Me.cmbUser.ListIndex))
    UnpackNodeTag Node.Tag, kIdx, ktyp, kid

    If kid > 0 And ktyp > 2 Then
        Set cmd = SetSQLStoredProcNR("usp_secOkToAccessObject", gDB, _
                "@objID", kid, "@usrID", usrID)
        Set rs = cmd.Execute
        rsOpen = True
        With rs
            If Not .EOF Then
                priv_read = ![priv_read]
                priv_modify = ![priv_modify]
                priv_delete = ![priv_delete]
            End If
        End With
        X = "Read: "
        If priv_read Then
            X = X & "YES"
        Else
            X = X & "NO"
        End If
        X = X & ", Modify: "
        If priv_modify Then
            X = X & "YES"
        Else
            X = X & "NO"
        End If
        X = X & ", Delete: "
        If priv_delete Then
            X = X & "YES"
        Else
            X = X & "NO"
        End If
        Me.txtAccess = X
    End If
OO_END:
    On Error Resume Next
    SetMousePointer smp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Set cmd = Nothing
    Exit Sub
OO_ERR:
    Ehandler Err.Number, Err.Description
    GoTo OO_END
End Sub
