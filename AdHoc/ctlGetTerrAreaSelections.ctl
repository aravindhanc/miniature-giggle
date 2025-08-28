VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.UserControl ctlGetTerrAreaSelections 
   ClientHeight    =   4755
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6315
   ScaleHeight     =   4755
   ScaleWidth      =   6315
   Begin VB.Frame frameCust 
      Caption         =   "2"
      Height          =   1815
      Index           =   2
      Left            =   600
      TabIndex        =   11
      Top             =   2760
      Width           =   3495
      Begin VB.CommandButton cmdClearAll 
         Caption         =   "Clear Selections"
         Height          =   375
         Index           =   2
         Left            =   1560
         TabIndex        =   14
         Top             =   240
         Width           =   1575
      End
      Begin VB.CommandButton cmdSelAll 
         Caption         =   "Select All"
         Height          =   375
         Index           =   2
         Left            =   240
         TabIndex        =   13
         Top             =   240
         Width           =   1095
      End
      Begin VB.ListBox lstSel 
         ForeColor       =   &H00000000&
         Height          =   960
         Index           =   2
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   12
         Top             =   720
         Width           =   3255
      End
   End
   Begin VB.Frame frameCust 
      Caption         =   "1"
      Height          =   1815
      Index           =   1
      Left            =   1440
      TabIndex        =   6
      Top             =   2280
      Width           =   3495
      Begin VB.ListBox lstSel 
         ForeColor       =   &H00000000&
         Height          =   960
         Index           =   1
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   9
         Top             =   720
         Width           =   3255
      End
      Begin VB.CommandButton cmdSelAll 
         Caption         =   "Select All"
         Height          =   375
         Index           =   1
         Left            =   240
         TabIndex        =   8
         Top             =   240
         Width           =   1095
      End
      Begin VB.CommandButton cmdClearAll 
         Caption         =   "Clear Selections"
         Height          =   375
         Index           =   1
         Left            =   1560
         TabIndex        =   7
         Top             =   240
         Width           =   1575
      End
   End
   Begin VB.Frame frameCust 
      Caption         =   "0"
      Height          =   1815
      Index           =   0
      Left            =   240
      TabIndex        =   2
      Top             =   1920
      Width           =   3495
      Begin VB.CommandButton cmdClearAll 
         Caption         =   "Clear Selections"
         Height          =   375
         Index           =   0
         Left            =   1560
         TabIndex        =   5
         Top             =   240
         Width           =   1575
      End
      Begin VB.CommandButton cmdSelAll 
         Caption         =   "Select All"
         Height          =   375
         Index           =   0
         Left            =   240
         TabIndex        =   4
         Top             =   240
         Width           =   1095
      End
      Begin VB.ListBox lstSel 
         ForeColor       =   &H00000000&
         Height          =   960
         Index           =   0
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   3
         Top             =   720
         Width           =   3255
      End
   End
   Begin VB.TextBox txtConnString 
      Height          =   285
      Left            =   5280
      TabIndex        =   1
      Top             =   480
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.TextBox txtWhere 
      Height          =   285
      Left            =   5280
      TabIndex        =   0
      Top             =   840
      Visible         =   0   'False
      Width           =   375
   End
   Begin MSComctlLib.TabStrip TabStrip1 
      Height          =   2295
      Left            =   0
      TabIndex        =   10
      Top             =   0
      Width           =   5055
      _ExtentX        =   8916
      _ExtentY        =   4048
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   1
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "ctlGetTerrAreaSelections"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Dim fLoading            As Boolean
Dim gConn               As ADODB.Connection

Property Let ConnectionString(inpConnStr As String)
    txtConnString = inpConnStr
    Set gConn = New ADODB.Connection
    gConn.Open txtConnString
    UserControl_Initialize
End Property
Property Get WhereClause() As String
    WhereClause = txtWhere
End Property
Property Get GetSelectedOffices() As String
    GetSelectedOffices = GetSelectionList(CInt(0))
End Property
Property Get GetSelectedTerritories() As String
    GetSelectedTerritories = GetSelectionList(CInt(1))
End Property
Property Get GetSelectedAreas() As String
    GetSelectedAreas = GetSelectionList(CInt(2))
End Property
Property Get GetSelectedOfficesKey() As String
    GetSelectedOfficesKey = GetSelectionListKey(CInt(0))
End Property
Property Get GetSelectedTerritoriesKey() As String
    GetSelectedTerritoriesKey = GetSelectionListKey(CInt(1))
End Property
Property Get GetSelectedAreasKey() As String
    GetSelectedAreasKey = GetSelectionListKey(CInt(2))
End Property
Property Get GetOfficeCount() As Long
    GetOfficeCount = lstSel(0).ListCount
End Property
Property Get GetTerritoryCount() As Long
    GetTerritoryCount = lstSel(1).ListCount
End Property
Property Get GetAreaCount() As Long
    GetAreaCount = lstSel(2).ListCount
End Property
Property Get GetSelectedOfficeCount() As Long
    GetSelectedOfficeCount = lstSel(0).selCount
End Property
Property Get GetSelectedTerritoryCount() As Long
    GetSelectedTerritoryCount = lstSel(1).selCount
End Property
Property Get GetSelectedAreaCount() As Long
    GetSelectedAreaCount = lstSel(2).selCount
End Property



Private Sub UserControl_Initialize()
    fLoading = True
    If Len(txtConnString) > 0 Then
        With TabStrip1
            .tabs.clear
            .tabs.Add 1, "OFFICE", "Office"
            .tabs.Add 2, "TERR", "Territory"
            .tabs.Add 3, "AREA", "Area"
        End With
        LoadRSFrame -1
        ShowVisFrame "OFFICE"
    End If
    fLoading = False
End Sub
Private Sub UserControl_Resize()
    On Error Resume Next
    Dim i   As Integer
    With TabStrip1
        .Left = ScaleLeft
        .height = ScaleHeight
        .Top = ScaleTop
        .width = ScaleWidth
        frameCust(0).Left = .ClientLeft
        frameCust(0).Top = .ClientTop
        frameCust(0).width = .ClientWidth
        frameCust(0).height = .ClientHeight
    End With
    With frameCust(0)
        .Caption = ""
        .BorderStyle = vb6BorderStyleNone
        For i = 1 To frameCust.UBound
            frameCust(i).Left = .Left
            frameCust(i).Top = .Top
            frameCust(i).width = .width
            frameCust(i).height = .height
            frameCust(i).Caption = ""
            frameCust(i).BorderStyle = vb6BorderStyleNone
        Next i
    End With
    With frameCust(0)
        For i = 0 To lstSel.UBound
            lstSel(i).width = .width - 120
            lstSel(i).height = .height - (cmdSelAll(i).Top + cmdSelAll(i).height + 50)
        Next i
    End With
End Sub
Private Sub cmdClearAll_Click(Index As Integer)
    Dim i   As Integer
    For i = 0 To lstSel(Index).ListCount - 1
        lstSel(Index).selected(i) = False
    Next i
End Sub
Private Sub cmdSelAll_Click(Index As Integer)
    Dim i   As Integer
    For i = 0 To lstSel(Index).ListCount - 1
        lstSel(Index).selected(i) = True
    Next i
End Sub
Private Sub lstSel_Click(Index As Integer)
    If Not fLoading Then LoadRSFrame Index
End Sub
Private Sub TabStrip1_Click()
    ShowVisFrame TabStrip1.SelectedItem.Key
End Sub
Private Sub ShowVisFrame(sKey As String)
    Dim i   As Integer
    For i = frameCust.LBound To frameCust.UBound
        frameCust(i).Visible = False
    Next i
    Select Case sKey
        Case "OFFICE"
            frameCust(0).Visible = True
        Case "TERR"
            frameCust(1).Visible = True
        Case "AREA"
            frameCust(2).Visible = True
    End Select
End Sub
Private Sub LoadRSFrame(Index As Integer)

    Dim rs      As ADODB.Recordset
    Dim x       As String
    Dim w       As String
    Dim w1      As String
    Dim rsOpen  As Boolean
    Dim osp     As VB6MousePointer
    Dim l       As Integer
    
    On Error GoTo LF_ERR
    txtWhere = ""
    fLoading = True
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    
    For l = Index To frameCust.UBound
        Select Case l
            Case -1
                If rsOpen Then
                    rsOpen = False
                    rs.Close
                End If
                Set rs = Nothing
                x = "select distinct office_id,office_name " & _
                    "from vw_OfficeTerrArea " & _
                    "where usr_uid='" & secLogonUsrUID & "' " & _
                    "order by office_name"
                Set rs = New ADODB.Recordset
                rs.Open x, gConn, adOpenForwardOnly, adLockReadOnly
                rsOpen = True
                lstSel(0).clear
                With rs
                    Do Until .EOF
                        lstSel(0).AddItem ![office_name] & " (" & ![office_id] & ")"
                        .MoveNext
                    Loop
                    cmdSelAll_Click 0
                    lstSel(0).ListIndex = 0
                End With
            Case 0
                If rsOpen Then
                    rsOpen = False
                    rs.Close
                End If
                Set rs = Nothing
                x = "select distinct territory_id,office_name, " & _
                    "territory_name " & _
                    "from vw_OfficeTerrArea " & _
                    "where usr_uid='" & secLogonUsrUID & "' "
                w = Load0Selections
                If Len(w) > 0 Then w = " and " & w
                w = w & " order by office_name,territory_name"
                x = x & w
                Set rs = New ADODB.Recordset
                rs.Open x, gConn, adOpenForwardOnly, adLockReadOnly
                rsOpen = True
                lstSel(1).clear
                With rs
                    Do Until .EOF
                        lstSel(1).AddItem ![office_name] & " / " & ![territory_name] & " (" & ![territory_id] & ")"
                        .MoveNext
                    Loop
                    cmdSelAll_Click 1
                    lstSel(1).ListIndex = 0
                End With
            Case 1
                If rsOpen Then
                    rsOpen = False
                    rs.Close
                End If
                Set rs = Nothing
                x = "select distinct territory_id,office_name, " & _
                    "territory_name,area_name,area_id " & _
                    "from vw_OfficeTerrArea " & _
                    "where usr_uid='" & secLogonUsrUID & "' "
                w = Load0Selections
                If Len(w) > 0 Then w = " and " & w
                w = Load1Selections
                If Len(w) > 0 Then w = " and " & w
                w = w & " order by territory_name,area_name"
                x = x & w
                Set rs = New ADODB.Recordset
                rs.Open x, gConn, adOpenForwardOnly, adLockReadOnly
                rsOpen = True
                lstSel(2).clear
                With rs
                    Do Until .EOF
                        lstSel(2).AddItem ![territory_name] & " / " & ![area_name] & " (" & ![area_id] & ")"
                        .MoveNext
                    Loop
                    cmdSelAll_Click 2
                    lstSel(2).ListIndex = 0
                End With
        End Select
    Next l
    
    BuildWhereClause
    
LF_END:
    On Error Resume Next
    fLoading = False
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LF_ERR:
    MsgBox Err.Description, , "Error: " & Err.Number
    GoTo LF_END
End Sub
Private Sub BuildWhereClause()

    Dim w           As String
    Dim w1          As String
    Dim w2          As String
    
    w = Load0Selections
    w1 = Load1Selections
    w2 = Load2Selections
    If Len(w) > 0 And Len(w1) > 0 Then
        w = w & " and " & w1
    Else
        If Len(w1) > 0 Then w = w1
    End If
    If Len(w) > 0 And Len(w2) > 0 Then
        w = w & " and " & w2
    Else
        If Len(w2) > 0 Then w = w2
    End If
    
    txtWhere = w
    
End Sub
Private Function Load0Selections() As String
    Dim i       As Integer
    Dim w       As String
    
    w = ""
    With lstSel(0)
        If .selCount > 0 And .selCount <> .ListCount Then
            For i = 0 To .ListCount - 1
                If lstSel(0).selected(i) Then
                    If w <> "" Then w = w & ","
                    w = w & UnpackRecID(lstSel(0).List(i))
                End If
            Next i
            w = "office_id in (" & w & ")"
        End If
    End With
    
    Load0Selections = w
    
End Function
Private Function Load1Selections() As String
    Dim i       As Integer
    Dim w       As String
    
    w = ""
    With lstSel(1)
        If .selCount > 0 And .selCount <> .ListCount Then
            For i = 0 To .ListCount - 1
                If lstSel(1).selected(i) Then
                    If w <> "" Then w = w & ","
                    w = w & UnpackRecID(lstSel(1).List(i))
                End If
            Next i
            w = "territory_id in (" & w & ")"
        End If
    End With
    
    Load1Selections = w
    
End Function
Private Function Load2Selections() As String
    Dim i       As Integer
    Dim w       As String
    
    w = ""
    With lstSel(2)
        If .selCount > 0 And .selCount <> .ListCount Then
            For i = 0 To .ListCount - 1
                If lstSel(2).selected(i) Then
                    If w <> "" Then w = w & ","
                    w = w & UnpackRecID(lstSel(2).List(i))
                End If
            Next i
            w = "area_id in (" & w & ")"
        End If
    End With
    
    Load2Selections = w
    
End Function
Private Function GetSelectionList(selIdx As Integer) As String
    
    Dim i   As Integer
    Dim c   As Integer
    Dim x   As String
    
    c = 0
    x = ""
    For i = 0 To lstSel(selIdx).ListCount - 1
        If lstSel(selIdx).selected(i) Then
            If c > 0 Then x = x & vbTab
            x = x & UnpackRecKey(lstSel(selIdx).List(i))
            c = c + 1
        End If
    Next i
    GetSelectionList = x
End Function
Private Function GetSelectionListKey(selIdx As Integer) As String
    
    Dim i   As Integer
    Dim c   As Integer
    Dim x   As String
    
    c = 0
    x = ""
    For i = 0 To lstSel(selIdx).ListCount - 1
        If lstSel(selIdx).selected(i) Then
            If c > 0 Then x = x & vbTab
            x = x & UnpackRecID(lstSel(selIdx).List(i))
            c = c + 1
        End If
    Next i
    GetSelectionListKey = x
End Function
Private Function UnpackRecID(recStr As String) As Long
    Dim l       As Long
    Dim s       As Long
    Dim i       As Long
    Dim r       As Long
    
    l = Len(recStr) - 1
    s = -1
    i = l
    r = -1
    
    Do Until i < 1 Or s > -1
        If mId$(recStr, i, 1) = "(" Then
            s = i
        Else
            i = i - 1
        End If
    Loop
    r = CLng(mId$(recStr, s + 1, l - s))
    UnpackRecID = r
    
End Function
Private Function UnpackRecKey(recStr As String) As String
    Dim l       As Long
    Dim s       As Long
    Dim i       As Long
    Dim r       As String
    
    l = Len(recStr) - 1
    s = -1
    i = l
    r = ""
    
    Do Until i < 1 Or s > -1
        If mId$(recStr, i, 1) = "(" Then
            s = i
        Else
            i = i - 1
        End If
    Loop
    If s > 1 Then r = Left$(recStr, s - 1)
    UnpackRecKey = Trim$(r)
    
End Function


