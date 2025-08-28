VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.MDIForm mdiOdyssey 
   BackColor       =   &H8000000C&
   Caption         =   "Odyssey"
   ClientHeight    =   6000
   ClientLeft      =   225
   ClientTop       =   855
   ClientWidth     =   10575
   Icon            =   "mdiOdyssey.frx":0000
   LinkTopic       =   "MDIForm1"
   StartUpPosition =   3  'Windows Default
   Begin VB.Timer timerCycle 
      Enabled         =   0   'False
      Index           =   0
      Left            =   960
      Top             =   5280
   End
   Begin VB.Timer timerCycle 
      Enabled         =   0   'False
      Index           =   1
      Left            =   1320
      Top             =   5280
   End
   Begin VB.PictureBox pBox 
      Align           =   1  'Align Top
      Height          =   5205
      Left            =   0
      ScaleHeight     =   5145
      ScaleWidth      =   10515
      TabIndex        =   0
      Top             =   0
      Width           =   10575
      Begin MSComctlLib.TreeView tvMenu 
         Height          =   4815
         Left            =   0
         TabIndex        =   1
         Top             =   0
         Width           =   2775
         _ExtentX        =   4895
         _ExtentY        =   8493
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
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   5280
      Top             =   240
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSComctlLib.ImageList gImageList 
      Left            =   5160
      Top             =   840
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   393216
   End
   Begin MSComctlLib.StatusBar stat 
      Align           =   2  'Align Bottom
      Height          =   495
      Left            =   0
      TabIndex        =   2
      Top             =   5505
      Width           =   10575
      _ExtentX        =   18653
      _ExtentY        =   873
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   8
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   3175
            MinWidth        =   3175
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   3246
            MinWidth        =   3246
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   3704
            MinWidth        =   3704
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   6
            Alignment       =   2
            Object.Width           =   2117
            MinWidth        =   2117
            TextSave        =   "28/06/2013"
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   2
            Object.Width           =   1764
            MinWidth        =   1764
            TextSave        =   "2:56 PM"
         EndProperty
         BeginProperty Panel6 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   1
            Enabled         =   0   'False
            Object.Width           =   1058
            MinWidth        =   1058
            TextSave        =   "CAPS"
         EndProperty
         BeginProperty Panel7 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   2
            Object.Width           =   1058
            MinWidth        =   1058
            TextSave        =   "NUM"
         EndProperty
         BeginProperty Panel8 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   3
            Enabled         =   0   'False
            Object.Width           =   1058
            MinWidth        =   1058
            TextSave        =   "INS"
         EndProperty
      EndProperty
   End
   Begin VB.Menu menFile 
      Caption         =   "&File"
      Begin VB.Menu menFileExpand 
         Caption         =   "E&xpand All Menu Nodes"
      End
      Begin VB.Menu menFileCollapse 
         Caption         =   "&Collapse All Menu Nodes"
      End
      Begin VB.Menu menFileTV 
         Caption         =   "&Reload Menu"
      End
      Begin VB.Menu menFileB1 
         Caption         =   "-"
      End
      Begin VB.Menu menFileExit 
         Caption         =   "E&xit"
      End
   End
   Begin VB.Menu menTool 
      Caption         =   "&Tools"
      Begin VB.Menu menToolImages 
         Caption         =   "Reload &Images"
      End
      Begin VB.Menu menToolCPwd 
         Caption         =   "Change &Password"
      End
      Begin VB.Menu menToolCODept 
         Caption         =   "Change &Office/Department"
      End
      Begin VB.Menu menToolTest 
         Caption         =   "Test"
      End
   End
   Begin VB.Menu menWin 
      Caption         =   "&Window"
      WindowList      =   -1  'True
      Begin VB.Menu menWinCascade 
         Caption         =   "&Cascade"
      End
      Begin VB.Menu menWinHor 
         Caption         =   "Tile Hori&zontal"
      End
      Begin VB.Menu menWinVer 
         Caption         =   "Tile &Vertical"
      End
      Begin VB.Menu menWinB1 
         Caption         =   "-"
      End
      Begin VB.Menu menWinCloseAll 
         Caption         =   "Close &All Windows"
      End
   End
   Begin VB.Menu menHelp 
      Caption         =   "&Help"
      Begin VB.Menu menHelpAbout 
         Caption         =   "&About"
      End
   End
End
Attribute VB_Name = "mdiOdyssey"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
 Option Explicit
' APP-3651 - KT 6/7/2016 - Odyssey Admin screens lost half of its right hand scroll bar
Const cMinH         As Long = 5400
Const cMinw         As Long = 7395
'Form to trigger redisplay when timer control fires
Const lcTmrFrm      As String = "frmARSchedInputQ"
Dim lrk             As Long

Private Sub MDIForm_Load()

    Me.Caption = GetTitleAndVersionString()
    If gTrustedConnection = 1 Then menToolCPwd.enabled = False
    stat.Panels(1).Text = gUSRName
    If gCONNECTED Then
        stat.Panels(2) = gDBTitle(gDBIdx)
    Else
        stat.Panels(2).Text = "NOT Connected"
    End If
    stat.Panels(3).Text = gUser_officeDept_Desc
    Me.height = 6870
    Me.width = 9705
    LoadGlobalImages Me.gImageList
    SetMenu
End Sub
Private Sub SetMenu()
    MDIForm_Resize
    LoadTV
End Sub
Private Sub MDIForm_Resize()

    Dim w           As Long
    
    On Error Resume Next
    With Me.pBox
        .height = Me.height - (Me.stat.height + 750)
    End With
    Me.tvMenu.Visible = True
    With Me.tvMenu
        .Top = Me.pBox.ScaleTop
        .Left = Me.pBox.ScaleLeft
        ' APP-3651 - KT 6/7/2016 - Odyssey Admin screens lost half of its right hand scroll bar
        '.width = Me.width - 150
        .width = Me.width - 350
        .height = Me.pBox.ScaleHeight
    End With
End Sub
Private Sub MDIForm_Unload(Cancel As Integer)
    menFileExit_Click
End Sub
Private Sub menFileCollapse_Click()
    ExpandAll False
End Sub
Private Sub menFileExit_Click()
    Dim i   As Integer
    Dim j   As Integer
    Dim numData&
    Dim Tmp&
    
    j = Forms.count
    Do Until j < 2
        i = 0
        Do Until i > j - 1
            If Forms(i).Name <> Me.Name Then
                Unload Forms(i)
                i = j
            Else
                i = i + 1
            End If
        Loop
        j = Forms.count
    Loop
   
'   Kill any objects that may still be left open
    KillWordApp
    EMailSignOFF
    Unload Me
    
End Sub
Private Sub menFileExpand_Click()
    ExpandAll True
End Sub
Private Sub menFileTV_Click()
    SetMenu
End Sub
Private Sub menHelpAbout_Click()
    frmAbout.Show vbModal
End Sub
Private Sub menToolCODept_Click()
    CheckUserDepartment secLogonUsrUID, True
    stat.Panels(3).Text = gUser_officeDept_Desc
End Sub
Private Sub menToolCPwd_Click()
    Dim f   As frmChangePassword
    Set f = New frmChangePassword
    With f
        gChangePWD_OK = False
        .txtDB = gDB.DefaultDatabase
        .txtSvr = gDBConnString(gDBIdx)
        .txtOldPWD = secLogonPWD
        .txtUsr = secLogonName
        .Show vbModal, Me
        If gChangePWD_OK Then
            MsgBox "You will have to log on again for the new password to take affect.", vbInformation, GetAppTitle
            menFileExit_Click
        End If
    End With
End Sub
Private Sub menToolImages_Click()
    LoadGlobalImages Me.gImageList
End Sub
Private Sub menToolOpt_Click()
    frmSecProgOptions.Show vbModal, Me
End Sub
Private Sub menToolTest_Click()
    frmARDestEnq.Show
End Sub
Private Sub menWinCascade_Click()
    Me.Arrange vbCascade
End Sub
Private Sub menWinCloseAll_Click()
    Dim i           As Integer
    Dim numF        As Integer
    Dim mainF       As String
    
    numF = Forms.count
    mainF = Me.Name
    'leave only the MDI loaded
    Do Until numF < 2
        i = 0
        For i = 0 To numF - 1
            If Forms(i).Name <> mainF Then
                Unload Forms(i)
                Exit For
            End If
        Next i
        numF = Forms.count
    Loop
End Sub
Private Sub menWinHor_Click()
    Me.Arrange vbTileHorizontal
End Sub
Private Sub menWinVer_Click()
    Me.Arrange vbTileVertical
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
    Dim b(0 To 2)       As Boolean
    Dim allowItem       As Boolean
    
    rsOpen = False
    osp = GetMousePointer
    On Error GoTo LTV_ERR
    
    If Me.gImageList.ListImages.count < 1 Then GoTo LTV_END
    
    tvMenu.Nodes.clear
    SetMousePointer vb6Hourglass
    rsSQL = "usp_secLoadMenu"
    If 1 = 2 Then
        Set cmd = SetSQLStoredProc(rsSQL, gDB, _
                "@usrUID", secLogonUsrUID, _
                "@svrMode", gDBServerMode(gDBIdx), _
                "@defID", -1)
    Else
        Set cmd = SetSQLStoredProc(rsSQL, gDB, _
                "@usrUID", secLogonUsrUID, _
                "@defID", -1)
    End If
    Set rs = cmd.Execute
    rsOpen = True
    
    On Error Resume Next
    
    With rs
        Do Until .EOF
            allowItem = True
            'If these menu items are Job Scheduler menu items
            If Trim$(rs.fields("m_key")) = "1_000022_" Or Trim$(rs.fields("m_parent")) = "1_000022_" Then
                'Only display if user is (office = APT Hampton, Department = Information Services, Security Code = ISYS)
                If gOffID <> 1 Or gDeptID <> 17 Or gSecureCode <> "ISYS" Then
                    allowItem = False
                End If
            End If
            
            If allowItem = True Then
                mIdx = CInt(.fields("menu_def_id").Value)
                nImage = intNullToZero(.fields("m_image"))
                nSelectedImage = intNullToZero(.fields("m_selectedimage"))
                nImage = minmaxImage(nImage)
                nSelectedImage = minmaxImage(nImage)
                If Trim$(rs.fields("m_parent")) = Format(mIdx, "000000") & "_000000_" Then
                    Set oNodex = _
                        tvMenu.Nodes.Add(, 1, _
                            Trim$(.fields("m_key")), _
                            Trim$(.fields("m_text")), _
                            nImage, nSelectedImage)
                    If Err.Number = 0 Then
                        oNodex.Tag = oNodex.Index & ":" & intNullToZero(![obj_type]) & ":" & intNullToZero(![obj_id])
                    Else
                        If Err.Number <> 35601 And Err.Number <> 91 Then
                            GoTo LTV_ERR
                        End If
                    End If
                Else 'All child nodes will have the parent key stored in the parent field
                    Set oNodex = _
                        tvMenu.Nodes.Add( _
                            Trim$(.fields("m_parent")), _
                            tvwChild, _
                            Trim$(.fields("m_key")), _
                            Trim$(.fields("m_text")), _
                            nImage, nSelectedImage)
                    If Err.Number = 0 Then
                        oNodex.Tag = oNodex.Index & ":" & intNullToZero(![obj_type]) & ":" & intNullToZero(![obj_id])
                    Else
                        If Err.Number <> 35601 And Err.Number <> 91 Then
                            GoTo LTV_ERR
                        End If
                    End If
                End If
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
    Ehandler Err.Number, Err.Description, "Error loading menu tree."
    GoTo LTV_END
End Sub
Private Function minmaxImage(intImg As Integer) As Integer
    Dim i   As Integer
    i = intImg
    'this enables random icons!!!!!
    'If secLogonUsrUID = 228 Then
     '   lrk = 1 + Int(Rnd(lrk) * Me.gImageList.ListImages.Count)
    '    i = lrk
    'End If
    If i > Me.gImageList.ListImages.count Then
        i = defMenuImage
    Else
        If i < 1 Then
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
Private Sub timerCycle_Timer(Index As Integer)
    triggerCount(Index) = triggerCount(Index) + 1
    If triggerCount(Index) > triggerInterval(Index) - 1 Then
        triggerCount(Index) = 0
        UpdateScreens
    End If
End Sub
Private Sub UpdateScreens()
    Dim t           As String
    Dim i           As Long
    If IsLoaded(lcTmrFrm) Then
        i = intNullToZero(frmARSchedInputQ.txtFire)
        i = i + 1
        frmARSchedInputQ.txtFire = i
    End If
End Sub

