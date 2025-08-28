VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmSecObjectRestrict 
   Caption         =   "Restricted Object Access"
   ClientHeight    =   5010
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8145
   ForeColor       =   &H00800000&
   Icon            =   "frmSecObjectRestrict.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   5010
   ScaleWidth      =   8145
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox pbox4 
      Align           =   2  'Align Bottom
      Height          =   495
      Left            =   0
      ScaleHeight     =   435
      ScaleWidth      =   8085
      TabIndex        =   6
      Top             =   4515
      Width           =   8145
      Begin VB.CommandButton cmdUpdate 
         Caption         =   "Update"
         Height          =   375
         Left            =   4800
         TabIndex        =   9
         Top             =   0
         Width           =   1215
      End
      Begin VB.CommandButton cmdDeleteUsers 
         Caption         =   "Delete"
         Height          =   375
         Left            =   3240
         TabIndex        =   8
         Top             =   0
         Width           =   1215
      End
      Begin VB.CommandButton cmdAddUsers 
         Caption         =   "Add Users"
         Height          =   375
         Left            =   0
         TabIndex        =   7
         Top             =   0
         Width           =   1215
      End
   End
   Begin VB.PictureBox pBox3 
      Align           =   3  'Align Left
      Height          =   2340
      Left            =   3255
      ScaleHeight     =   2280
      ScaleWidth      =   4740
      TabIndex        =   4
      Top             =   2175
      Width           =   4800
      Begin MSDataGridLib.DataGrid grd1 
         Height          =   1335
         Left            =   0
         TabIndex        =   5
         Top             =   0
         Width           =   2895
         _ExtentX        =   5106
         _ExtentY        =   2355
         _Version        =   393216
         AllowUpdate     =   -1  'True
         Appearance      =   0
         BorderStyle     =   0
         HeadLines       =   1
         RowHeight       =   15
         RowDividerStyle =   0
         AllowDelete     =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   2
         BeginProperty Column00 
            DataField       =   ""
            Caption         =   ""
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
         BeginProperty Column01 
            DataField       =   ""
            Caption         =   ""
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
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
            EndProperty
            BeginProperty Column01 
            EndProperty
         EndProperty
      End
   End
   Begin VB.PictureBox pBox2 
      Align           =   3  'Align Left
      BorderStyle     =   0  'None
      Height          =   2340
      Left            =   0
      ScaleHeight     =   2340
      ScaleWidth      =   3255
      TabIndex        =   2
      Top             =   2175
      Width           =   3255
      Begin VB.ListBox lstUsr 
         ForeColor       =   &H00800000&
         Height          =   1425
         Left            =   0
         MultiSelect     =   2  'Extended
         TabIndex        =   3
         Top             =   120
         Width           =   2895
      End
   End
   Begin VB.PictureBox pBox1 
      Align           =   1  'Align Top
      BorderStyle     =   0  'None
      Height          =   2175
      Left            =   0
      ScaleHeight     =   2175
      ScaleWidth      =   8145
      TabIndex        =   0
      Top             =   0
      Width           =   8145
      Begin VB.ListBox lstObj 
         Columns         =   2
         Height          =   2010
         Left            =   0
         TabIndex        =   1
         Top             =   0
         Width           =   7815
      End
   End
   Begin VB.Menu menPop1 
      Caption         =   "Pop1"
      Visible         =   0   'False
      Begin VB.Menu menP1Read 
         Caption         =   "Read Only"
         Index           =   0
      End
      Begin VB.Menu menP1Read 
         Caption         =   "Modify Access"
         Index           =   1
      End
      Begin VB.Menu menP1Read 
         Caption         =   "Delete Access"
         Index           =   2
      End
      Begin VB.Menu menP1Read 
         Caption         =   "Modify and Delete"
         Index           =   3
      End
   End
End
Attribute VB_Name = "frmSecObjectRestrict"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim aRs             As ADODB.Recordset

Private Sub cmdAddUsers_Click()
    AddSelectedItems
End Sub
Private Sub cmdDeleteUsers_Click()
    aRs.Delete
End Sub
Private Sub cmdUpdate_Click()
    UpdateSecuritySettings
End Sub
Private Sub menP1Read_Click(Index As Integer)
    Dim d       As Boolean
    Dim m       As Boolean
    d = False
    m = False
    Select Case Index
        Case 1
            m = True
        Case 2
            d = True
        Case 3
            m = True
            d = True
    End Select
    With Me.grd1
        .Columns(3) = m
        .Columns(4) = d
    End With
End Sub
Private Sub Form_Load()
    LoadObjectList
End Sub
Private Sub Form_Activate()
    If gDBIdx <> 0 Then
        MsgBox "You must be signed onto the LIVE database to run this option.", vbInformation, GetAppTitle
        Unload Me
    End If
End Sub
Private Sub Form_Resize()
    Dim h       As Long
    On Error Resume Next
    If Me.width < 8070 Then Me.width = 8070
    If Me.height < 4410 Then Me.height = 4410
    h = Me.height / 3
    With Me.pBox1
        .height = h
        .width = Me.width
        Me.lstObj.height = .height - 50
        Me.lstObj.width = .width - 50
    End With
    With Me.pBox2
        .height = h * 2
        .Top = Me.pBox1.height + 50
        Me.lstUsr.width = .width - 50
        Me.lstUsr.height = .height - 50
        Me.pBox3.height = .height
        Me.pBox3.width = Me.width - (.width + 150)
        Me.pBox3.Top = .Top
    End With
    With Me.pBox3
        Me.grd1.Left = 0
        Me.grd1.width = .width - 50
        Me.grd1.height = .height - 50
    End With
    SetGridColWidths
End Sub
Private Sub grd1_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
    If Button = vbRightButton Then
        PopupMenu menPop1
    End If
End Sub
Private Sub lstObj_Click()
    Dim i       As Long
    i = UnpackListKey(Me.lstObj)
    LoadUsers i
    LoadObjects i
End Sub
Private Sub AddSelectedItems()

    Dim i       As Integer
    Dim uk      As Long
    Dim ok      As Long
    Dim smp     As VB6MousePointer
    
    On Error GoTo ASI_ERR
    smp = GetMousePointer

    ok = UnpackListKey(Me.lstObj)
    With Me.lstUsr
        If .selCount < 1 Then GoTo ASI_END
        SetMousePointer vb6Hourglass
        For i = 0 To .ListCount - 1
            If .selected(i) Then
                uk = UnpackListKey(.List(i))
                aRs.AddNew
                aRs![usr_id] = GetListText(.List(i))
                aRs![usr_uid] = uk
                aRs![obj_id] = ok
                aRs![modify_access] = False
                aRs![delete_access] = False
                aRs.Update
            End If
        Next i
    End With

ASI_END:
    On Error Resume Next
    SetMousePointer smp
    Exit Sub
ASI_ERR:
    Ehandler Err.Number, Err.Description
    GoTo ASI_END
End Sub
Private Sub LoadObjectList()

    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim x           As String
    Dim smp         As VB6MousePointer
    
    smp = GetMousePointer
    rsOpen = False
    On Error GoTo LOL_ERR
    Me.lstObj.clear
    
    x = "select obj_id,obj_default_desc from  secObjects " & _
        "where restricted=1"
    SetMousePointer vb6Hourglass
    Set rs = New ADODB.Recordset
    rs.Open x, gDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs
        Do Until .EOF
            Me.lstObj.AddItem ![obj_default_desc] & " (" & ![obj_id] & ")"
            .MoveNext
        Loop
    End With
    
LOL_END:
    On Error Resume Next
    SetMousePointer smp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LOL_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LOL_END
End Sub
Private Sub LoadUsers(objK As Long)

    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim x           As String
    Dim smp         As VB6MousePointer
    
    smp = GetMousePointer
    rsOpen = False
    On Error GoTo LU_ERR
    Me.lstUsr.clear
    x = "select  u.usr_id,u.usr_uid " & _
        "from users as u " & _
        "left join secObjectsAccess as a " & _
        "on u.usr_uid=a.usr_uid and a.obj_id=" & objK & _
        " Where a.usr_uid Is Null " & _
        "order by u.usr_id"
    SetMousePointer vb6Hourglass
    Set rs = New ADODB.Recordset
    rs.Open x, gDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs
        Do Until .EOF
            Me.lstUsr.AddItem ![usr_id] & " (" & ![usr_uid] & ")"
            .MoveNext
        Loop
    End With
        
LU_END:
    On Error Resume Next
    SetMousePointer smp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LU_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LU_END
End Sub
Private Sub LoadObjects(objK As Long)

    Dim rs          As ADODB.Recordset
    Dim f           As ADODB.Field
    Dim rsOpen      As Boolean
    Dim x           As String
    Dim smp         As VB6MousePointer
    
    smp = GetMousePointer
    rsOpen = False
    Set aRs = New ADODB.Recordset
    Set rs = New ADODB.Recordset
    On Error GoTo LU_ERR

    x = "select  u.usr_id,u.usr_uid,a.obj_id," & _
        "a.modify_access , a.delete_access " & _
        "from secObjectsAccess as a " & _
        "inner join users as u on a.usr_uid=u.usr_uid " & _
        "where a.obj_id=" & objK & _
        " order by u.usr_id"
    SetMousePointer vb6Hourglass
    rs.Open x, gDB, adOpenForwardOnly, adLockReadOnly
    With rs
        For Each f In .Fields
            aRs.Fields.Append f.Name, f.Type, f.DefinedSize, adFldMayBeNull
        Next
        aRs.Open
        Do Until .EOF
            aRs.AddNew
            For Each f In .Fields
                aRs.Fields(f.Name) = f.Value
            Next
            aRs.Update
            .MoveNext
        Loop
    End With
    Set Me.grd1.DataSource = aRs
    SetGridColWidths
    
LU_END:
    On Error Resume Next
    SetMousePointer smp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LU_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LU_END
End Sub
Private Sub UpdateSecuritySettings()

    Dim rs          As ADODB.Recordset
    Dim f           As ADODB.Field
    Dim rsOpen      As Boolean
    Dim x           As String
    Dim ok          As Long
    Dim r           As Long
    Dim smp         As VB6MousePointer
    
    smp = GetMousePointer
    rsOpen = False
    On Error GoTo USS_ERR
    ok = UnpackListKey(Me.lstObj)
    r = 0
    SetMousePointer vb6Hourglass
    
    x = "delete from secObjectsAccess where obj_id=" & ok
    gDB.Execute x
    x = "select * from secObjectsAccess where obj_id=-1"
    Set rs = New ADODB.Recordset
    rs.Open x, gDB, adOpenDynamic, adLockOptimistic
    rsOpen = True
    With aRs
        .MoveFirst
        Do Until .EOF
            rs.AddNew
            rs![obj_id] = ok
            rs![usr_uid] = ![usr_uid]
            rs![modify_access] = ![modify_access]
            rs![delete_access] = ![delete_access]
            rs.Update
            r = r + 1
            .MoveNext
        Loop
    End With
    
    MsgBox "Total records updated=" & r, vbInformation, GetAppTitle
    
USS_END:
    On Error Resume Next
    SetMousePointer smp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
USS_ERR:
    Ehandler Err.Number, Err.Description
    GoTo USS_END
End Sub
Private Function UnpackListKey(strLi As String) As Long
    
    Dim x   As String
    Dim i   As Long
    Dim p   As Long
    
    x = Trim$(strLi)
    i = Len(x)
    p = 0
    UnpackListKey = -1
    Do Until p > 0 Or i < 1
        If mId$(x, i, 1) = "(" Then
            p = i
        Else
            i = i - 1
        End If
    Loop
    If p > 0 Then
        UnpackListKey = CLng(mId$(x, p + 1, Len(x) - (p + 1)))
    End If
End Function
Private Function GetListText(strLi As String) As String
    
    Dim x   As String
    Dim i   As Long
    Dim p   As Long
    
    x = Trim$(strLi)
    i = Len(x)
    p = 0
    GetListText = ""
    Do Until p > 0 Or i < 1
        If mId$(x, i, 1) = "(" Then
            p = i
        Else
            i = i - 1
        End If
    Loop
    If p > 0 Then
        GetListText = Trim$(Left$(x, p - 1))
    End If
End Function
Private Sub SetGridColWidths()
    With Me.grd1
        .Columns(1).width = 0
        .Columns(2).width = 0
        .Columns(3).NumberFormat = "Yes/No"
        .Columns(4).NumberFormat = "Yes/No"
    End With
End Sub
