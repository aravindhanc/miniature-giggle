VERSION 5.00
Begin VB.Form frmSecUpdate 
   Caption         =   "Update Security Tables"
   ClientHeight    =   9045
   ClientLeft      =   2145
   ClientTop       =   720
   ClientWidth     =   9300
   Icon            =   "frmSecUpdate.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   9045
   ScaleWidth      =   9300
   Begin VB.Frame Frame2 
      Caption         =   "Security Tables to Copy"
      Height          =   5895
      Left            =   0
      TabIndex        =   8
      Top             =   3000
      Width           =   3615
      Begin VB.CommandButton cmdClearAll 
         Caption         =   "Clear All"
         Height          =   375
         Index           =   1
         Left            =   2040
         TabIndex        =   13
         Top             =   5400
         Width           =   1335
      End
      Begin VB.CommandButton cmdSelAll 
         Caption         =   "Select All"
         Height          =   375
         Index           =   1
         Left            =   120
         TabIndex        =   11
         Top             =   5400
         Width           =   1335
      End
      Begin VB.ListBox lstTabs 
         Height          =   5010
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   9
         Top             =   240
         Width           =   3375
      End
   End
   Begin VB.CommandButton cmdClear 
      Caption         =   "Clear List"
      Height          =   375
      Left            =   3960
      TabIndex        =   6
      Top             =   120
      Width           =   1575
   End
   Begin VB.ListBox lstStat 
      Height          =   7665
      Left            =   3840
      TabIndex        =   5
      Top             =   600
      Width           =   5295
   End
   Begin VB.CommandButton cmdRun 
      Caption         =   "Run Update"
      Height          =   375
      Left            =   7440
      TabIndex        =   4
      Top             =   120
      Width           =   1575
   End
   Begin VB.Frame Frame1 
      Caption         =   "Select Databases to update"
      Height          =   2655
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   3615
      Begin VB.CommandButton cmdConnect 
         Caption         =   "Connect"
         Height          =   255
         Index           =   3
         Left            =   2280
         TabIndex        =   18
         Top             =   1560
         Width           =   1215
      End
      Begin VB.CheckBox chkupd 
         Caption         =   "Training"
         Height          =   255
         Index           =   3
         Left            =   240
         TabIndex        =   17
         Top             =   1560
         Width           =   1455
      End
      Begin VB.CommandButton cmdConnect 
         Caption         =   "Connect"
         Height          =   255
         Index           =   2
         Left            =   2280
         TabIndex        =   16
         Top             =   1200
         Width           =   1215
      End
      Begin VB.CommandButton cmdConnect 
         Caption         =   "Connect"
         Height          =   255
         Index           =   1
         Left            =   2280
         TabIndex        =   15
         Top             =   840
         Width           =   1215
      End
      Begin VB.CommandButton cmdConnect 
         Caption         =   "Connect"
         Height          =   255
         Index           =   0
         Left            =   2280
         TabIndex        =   14
         Top             =   480
         Width           =   1215
      End
      Begin VB.CommandButton cmdClearAll 
         Caption         =   "Clear All"
         Height          =   375
         Index           =   0
         Left            =   2160
         TabIndex        =   12
         Top             =   2160
         Width           =   1335
      End
      Begin VB.CommandButton cmdSelAll 
         Caption         =   "Select All"
         Height          =   375
         Index           =   0
         Left            =   120
         TabIndex        =   10
         Top             =   2160
         Width           =   1335
      End
      Begin VB.CheckBox chkupd 
         Caption         =   "Data Warehouse"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   3
         Top             =   1200
         Width           =   1575
      End
      Begin VB.CheckBox chkupd 
         Caption         =   "Development"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   2
         Top             =   840
         Width           =   1455
      End
      Begin VB.CheckBox chkupd 
         Caption         =   "Test"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   1
         Top             =   480
         Width           =   1455
      End
      Begin VB.Label Label1 
         Caption         =   "Source database is Odyssey LIVE"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         TabIndex        =   7
         Top             =   240
         Width           =   3135
      End
   End
End
Attribute VB_Name = "frmSecUpdate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim srcDB                       As ADODB.Connection
Const numDB                     As Integer = 4
Dim destDB(0 To numDB - 1)      As ADODB.Connection
Dim destUsr(0 To numDB - 1)     As String
Dim destPwd(0 To numDB - 1)     As String
Dim destTrusted(0 To numDB - 1) As Boolean

Private Sub chkUpd_Click(Index As Integer)
    If Me.chkupd(Index) = 1 Then
        Me.cmdConnect(Index).enabled = True
    Else
        Me.cmdConnect(Index).enabled = False
    End If
End Sub
Private Sub cmdClear_Click()
    Me.lstStat.clear
End Sub
Private Sub cmdClearAll_Click(Index As Integer)
    Dim i       As Integer
    Select Case Index
        Case 0
            For i = 0 To Me.chkupd.count - 1
                Me.chkupd(i) = 0
            Next i
        Case 1
            For i = 0 To Me.lstTabs.ListCount - 1
                Me.lstTabs.Selected(i) = False
            Next i
    End Select
End Sub
Private Sub cmdConnect_Click(Index As Integer)
    If Me.cmdConnect(Index).Caption = "Connect" Then
        ConnectToDB Index
    Else
        Set destDB(Index) = Nothing
        Me.cmdConnect(Index).Caption = "Connect"
    End If
End Sub
Private Sub cmdSelAll_Click(Index As Integer)
    Dim i       As Integer
    Select Case Index
        Case 0
            For i = 0 To Me.chkupd.count - 1
                Me.chkupd(i) = 1
            Next i
        Case 1
            For i = 0 To Me.lstTabs.ListCount - 1
                Me.lstTabs.Selected(i) = True
            Next i
    End Select
End Sub
Private Sub cmdRun_Click()
    Dim i       As Integer
    Dim j       As Integer
    Dim c       As Integer
    Dim mResp   As Integer
    j = 0
    c = 0
    For i = Me.chkupd.LBound To Me.chkupd.UBound
        If Me.chkupd(i).Value = 1 Then
            j = j + 1
            If Me.cmdConnect(i).Caption <> "Disconnect" Then
                MsgBox Me.chkupd(i).Caption & " is disconected.", vbInformation, GetAppTitle
            Else
                c = c + 1
            End If
        End If
    Next i
    If j < 1 Then
        MsgBox "Please select something to update.", vbInformation, GetAppTitle
    Else
        If Me.lstTabs.selCount < 1 Then
            MsgBox "No tables selected to copy.", vbInformation, GetAppTitle
        Else
            If c = j Then
                mResp = MsgBox("Ready to copy security tables from live?", vbYesNo + vbDefaultButton1 + vbQuestion, GetAppTitle)
                If mResp = vbYes Then RunUpdate
            End If
        End If
    End If
End Sub
Private Sub Form_Activate()
    If gDBIdx <> 0 Then
        MsgBox "You must be signed onto the LIVE database to run this option.", vbInformation, GetAppTitle
        Unload Me
    End If
End Sub
Private Sub Form_Load()
    Dim i   As Integer
      
    Set srcDB = gDB
    Me.lstStat.clear
    For i = Me.chkupd.LBound To Me.chkupd.UBound
        Me.chkupd(i).Value = 0
        Me.cmdConnect(i).enabled = False
    Next i
    For i = 0 To numDB - 1
        destUsr(i) = secLogonName
        destPwd(i) = ""
        destTrusted(i) = False
    Next i
    With Me.lstTabs
        .clear
        .AddItem "users"
        .AddItem "secGroups"
        .AddItem "secGroupUsers"
        .AddItem "secMenuItems"
        .AddItem "secObjects"
        .AddItem "secObjectsGroups"
        .AddItem "secObjectsAccess"
        .AddItem "secReportTriggers"
        .AddItem "secRowAccess"
        .AddItem "secRowGroups"
        .AddItem "secRowGroupUsers"
        .AddItem "secRowTypes"
        .AddItem "user_brands"
        .AddItem "user_departments"
        .AddItem "user_product_types"
        .AddItem "user_territories"
        .AddItem "user_tour_classifications"
        .AddItem "user_tour_markets"
    End With
    
End Sub
Private Sub RunUpdate()

    Dim tbNam       As String
    Dim lIdx        As Integer
    Dim dIdx        As Integer
    
    On Error GoTo RU_ERR
    
    For lIdx = 0 To Me.lstTabs.ListCount - 1
        If Me.lstTabs.Selected(lIdx) Then
            tbNam = Me.lstTabs.List(lIdx)
            For dIdx = 0 To Me.chkupd.count - 1
                If Me.chkupd(dIdx).Value = 1 Then
                    CopyOdysseyTable tbNam, srcDB, dIdx
                End If
            Next dIdx
        End If
    Next lIdx
    
    Add2StatLst "Copy Completed."
    
RU_END:
    On Error Resume Next
    Exit Sub
RU_ERR:
    Ehandler Err.Number, Err.Description
    GoTo RU_END
End Sub
Private Sub CopyOdysseyTable(tbName As String, _
                            srcDB As ADODB.Connection, _
                            destIdx As Integer)

    Dim iRS         As ADODB.Recordset
    Dim oRS         As ADODB.Recordset
    Dim f           As ADODB.Field
    Dim iRSOpen     As Boolean
    Dim oRSOpen     As Boolean
    Dim tranON      As Boolean
    
    Dim d           As Long
    Dim n           As Long
    Dim x           As String
    Dim pfx         As String
    Dim smp         As VB6MousePointer
    
    Select Case destIdx
        Case 0
            pfx = "Test - "
        Case 1
            pfx = "Dev - "
        Case 2
            pfx = "W/H - "
        Case 3
            pfx = "Training - "
    End Select
    
    iRSOpen = False
    oRSOpen = False
    tranON = False
    smp = GetMousePointer
    SetMousePointer vb6Hourglass
    On Error GoTo COT_ERR
    
    Add2StatLst "Loading table " & pfx & tbName & "..."
    
    
    destDB(destIdx).BeginTrans
    tranON = True
    
    ' Store the current user passwords in a temp table
    If UCase(tbName) = "USERS" And (destIdx = 0 Or destIdx = 1) Then
        x = "truncate table dbo.secUsersUpdate; insert into dbo.secUsersUpdate (usr_id, odyssey_password) select usr_id, odyssey_password from dbo.users"
        destDB(destIdx).Execute x, d
    End If
    
    x = "truncate table " & tbName
    destDB(destIdx).Execute x, d
    x = "select * from " & tbName
    Set iRS = New ADODB.Recordset
    Set oRS = New ADODB.Recordset
    iRS.Open x, srcDB, adOpenForwardOnly, adLockReadOnly
    iRSOpen = True
    x = "select * from " & tbName & " where 1=2"
    oRS.Open x, destDB(destIdx), adOpenDynamic, adLockOptimistic
    oRSOpen = True
    n = 0
    With iRS
        Do Until .EOF
            oRS.AddNew
            For Each f In .fields
                oRS.fields(f.Name) = f.Value
            Next
            oRS.Update
            n = n + 1
            .MoveNext
        Loop
    End With
    
    'Restore the Training/Development passwords
    If UCase(tbName) = "USERS" And (destIdx = 0 Or destIdx = 1) Then
       x = "update dbo.users " & _
            " set users.odyssey_password = case " & _
            " when secUsersUpdate.usr_id is not null then secUsersUpdate.odyssey_password " & _
            " else EncryptByPassPhrase('" & gEncryptionPhrase1 & "', '" & gDefaultPassword & "')" & _
            " end " & _
            " from dbo.users " & _
            " left join dbo.secUsersUpdate on users.usr_id = secUsersUpdate.usr_id "
       destDB(destIdx).Execute x, d
       
       x = "truncate table dbo.secUsersUpdate"
       destDB(destIdx).Execute x, d
    End If
       
    destDB(destIdx).CommitTrans
    tranON = False
    
    Add2StatLst pfx & tbName & " loaded. Rows=" & n
    
COT_END:
    On Error Resume Next
    If tranON Then
        destDB(destIdx).RollbackTrans
        tranON = False
    End If
    SetMousePointer smp
    If iRSOpen Then
        iRSOpen = False
        iRS.Close
    End If
    If oRSOpen Then
        oRSOpen = False
        oRS.Close
    End If
    Set oRS = Nothing
    Set iRS = Nothing

    Exit Sub
COT_ERR:
    Add2StatLst "Error: " & Err.Number & " - " & Err.Description
    Ehandler Err.Number, Err.Description, "Error updating " & tbName
    GoTo COT_END
End Sub
Private Sub Add2StatLst(mTxt As String)
    On Error Resume Next
    Me.lstStat.AddItem Format(Now(), "hh:mm:ss") & " - " & mTxt
    Me.lstStat.ListIndex = Me.lstStat.ListCount - 1
End Sub
Private Sub ConnectToDB(Index As Integer)

    Dim x               As String
    Dim Y               As String
    Dim f               As frmSQLConnect
    
    On Error GoTo CDB_ERR
    
    Select Case Index
        Case 0
            x = "Odyssey Training"
        Case 1
            x = "Odyssey Development"
        Case 2
            x = "Data Warehouse"
        Case 3
            x = "Odyssey Staging"
    End Select
    Y = gDBConnString(Index + 1)
    
    Set f = New frmSQLConnect
    With f
        gDBCopyUsr = destUsr(Index)
        gDBCopyPwd = destPwd(Index)
        gDBCopyTrusted = destTrusted(Index)
        load f
        f.txtSrvr = x
        f.Show vbModal, Me
        If gDBCopyOk Then
            destUsr(Index) = gDBCopyUsr
            destPwd(Index) = gDBCopyPwd
            destTrusted(Index) = gDBCopyTrusted
            Set destDB(Index) = New ADODB.Connection
            If gDBCopyTrusted Then
                destDB(Index).Open gDBConnString(Index + 1)
            Else
                destDB(Index).Open _
                        gDBConnString(Index + 1), _
                        destUsr(Index), destPwd(Index)
            End If
            Me.cmdConnect(Index).Caption = "Disconnect"
        End If
    End With
CDB_END:
    On Error Resume Next
    Exit Sub
CDB_ERR:
    Ehandler Err.Number, Err.Description
    GoTo CDB_END
End Sub
Private Sub Form_Resize()
    Dim w       As Long
    On Error Resume Next
    If Me.width < 7995 Then Me.width = 7995
    If Me.height < 6405 Then Me.height = 6405
    Me.lstStat.width = Me.width - (Me.Frame1.Left + Me.Frame1.width + 300)
    Me.lstStat.height = Me.height - (Me.cmdRun.Top + Me.cmdRun.height + 450)
End Sub
Private Sub Form_Unload(Cancel As Integer)
    Dim i As Integer
    For i = 0 To numDB - 1
        Set destDB(i) = Nothing
    Next i
    Set srcDB = Nothing
End Sub
