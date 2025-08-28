VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.UserControl ctlGetCtryCity 
   ClientHeight    =   4275
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6090
   ScaleHeight     =   4275
   ScaleWidth      =   6090
   Begin VB.TextBox txtWhere 
      Height          =   285
      Left            =   5280
      TabIndex        =   9
      Top             =   840
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.TextBox txtConnString 
      Height          =   285
      Left            =   5280
      TabIndex        =   8
      Top             =   480
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Frame frameCust 
      Caption         =   "0"
      Height          =   1815
      Index           =   0
      Left            =   240
      TabIndex        =   4
      Top             =   1920
      Width           =   3495
      Begin VB.ListBox lstSel 
         ForeColor       =   &H00C00000&
         Height          =   960
         Index           =   0
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   7
         Top             =   720
         Width           =   3255
      End
      Begin VB.CommandButton cmdSelAll 
         Caption         =   "Select All"
         Height          =   375
         Index           =   0
         Left            =   240
         TabIndex        =   6
         Top             =   240
         Width           =   1095
      End
      Begin VB.CommandButton cmdClearAll 
         Caption         =   "Clear Selections"
         Height          =   375
         Index           =   0
         Left            =   1560
         TabIndex        =   5
         Top             =   240
         Width           =   1575
      End
   End
   Begin VB.Frame frameCust 
      Caption         =   "1"
      Height          =   1815
      Index           =   1
      Left            =   1440
      TabIndex        =   0
      Top             =   2280
      Width           =   3495
      Begin VB.CommandButton cmdClearAll 
         Caption         =   "Clear Selections"
         Height          =   375
         Index           =   1
         Left            =   1560
         TabIndex        =   3
         Top             =   240
         Width           =   1575
      End
      Begin VB.CommandButton cmdSelAll 
         Caption         =   "Select All"
         Height          =   375
         Index           =   1
         Left            =   240
         TabIndex        =   2
         Top             =   240
         Width           =   1095
      End
      Begin VB.ListBox lstSel 
         ForeColor       =   &H00008000&
         Height          =   960
         Index           =   1
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   1
         Top             =   720
         Width           =   3255
      End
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
Attribute VB_Name = "ctlGetCtryCity"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Dim fLoading            As Boolean
Dim gConn               As ADODB.Connection
Dim clearing            As Boolean
Dim eventsObj           As New clsGetCtryCity


Public Property Get Events() As clsGetCtryCity
    Set Events = eventsObj ' returns the object reference
End Property
Property Let ConnectionString(inpConnStr As String)
    clearing = False
    txtConnString = inpConnStr
    Set gConn = New ADODB.Connection
    gConn.Open txtConnString
End Property
Public Sub InitControl(SelectAllItems As Boolean)
    UserControl_Initialize
    LoadRSFrame -1, SelectAllItems
    ShowVisFrame "CTRY"
End Sub
Property Get SelectAllButtonEnabled(Index As Integer) As Boolean
    SelectAllButtonEnabled = cmdSelAll(Index).enabled
End Property
Public Sub EnableSelectAllButton(Index As Integer, enabled As Boolean)
    cmdSelAll(Index).enabled = enabled
End Sub
Property Get WhereClause() As String
    WhereClause = txtWhere
End Property
Property Get GetSelectedCountries() As String
    GetSelectedCountries = GetSelectionList(CInt(0))
End Property
Property Get GetSelectedCities() As String
    GetSelectedCities = GetSelectionList(CInt(1))
End Property
Property Get GetSelectedCountriesKey() As String
    GetSelectedCountriesKey = GetSelectionListKey(CInt(0))
End Property
Property Get GetSelectedCitiesKey() As String
    GetSelectedCitiesKey = GetSelectionListKey(CInt(1))
End Property
Property Get GetCountryCount() As Long
    GetCountryCount = lstSel(0).ListCount
End Property
Property Get GetCityCount() As Long
    GetCityCount = lstSel(1).ListCount
End Property
Property Get GetSelectedCountryCount() As Long
    GetSelectedCountryCount = lstSel(0).selCount
End Property
Property Get GetSelectedCityCount() As Long
    GetSelectedCityCount = lstSel(1).selCount
End Property
Public Sub clear(Index As Integer)
    Dim i   As Integer
    Dim j   As Integer
    clearing = True
    For j = Index To lstSel.UBound
        For i = 0 To lstSel(j).ListCount - 1
            lstSel(j).Selected(i) = False
        Next i
    Next j
    clearing = False
End Sub


Private Sub UserControl_Initialize()
    fLoading = True
    If Len(txtConnString) > 0 Then
        With TabStrip1
            .tabs.clear
            .tabs.Add 1, "CTRY", "Country"
            .tabs.Add 2, "CITY", "City"
        End With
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
        For i = frameCust.LBound + 1 To frameCust.UBound
            frameCust(i).Left = .Left
            frameCust(i).Top = .Top
            frameCust(i).width = .width
            frameCust(i).height = .height
            frameCust(i).Caption = ""
            frameCust(i).BorderStyle = vb6BorderStyleNone
        Next i
    End With
    With frameCust(0)
        For i = lstSel.LBound To lstSel.UBound
            lstSel(i).width = .width - 200
            lstSel(i).height = .height - (cmdSelAll(i).Top + cmdSelAll(i).height + 150)
        Next i
    End With
    
End Sub
Private Sub cmdClearAll_Click(Index As Integer)
    Dim i   As Integer
    clearing = True
    For i = 0 To lstSel(Index).ListCount - 1
        lstSel(Index).Selected(i) = False
    Next i
    clearing = False
    LoadRSFrame Index
End Sub
Private Sub cmdSelAll_Click(Index As Integer)
    Dim i   As Integer
    clearing = True
    For i = 0 To lstSel(Index).ListCount - 1
        lstSel(Index).Selected(i) = True
    Next i
    clearing = False
    LoadRSFrame Index
End Sub
Private Sub lstSel_Click(Index As Integer)
    If Not fLoading And Not clearing Then
        LoadRSFrame Index, True
        Select Case Index
            Case 0
                PropertyChanged "Country"
                eventsObj.FireControlChange "Country"
            Case 1
                PropertyChanged "City"
                eventsObj.FireControlChange "City"
        End Select
    End If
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
        Case "CTRY"
            frameCust(0).Visible = True
        Case "CITY"
            frameCust(1).Visible = True
    End Select
End Sub
Private Sub LoadRSFrame(Index As Integer, Optional SelectAllItems As Boolean)

    Dim rs      As ADODB.Recordset
    Dim x       As String
    Dim w       As String
    Dim w1      As String
    Dim rsOpen  As Boolean
    Dim osp     As VB6MousePointer
    Dim l       As Integer
    Dim sai     As Boolean
    
    On Error GoTo LF_ERR
    txtWhere = ""
    fLoading = True
    osp = GetMousePointer
    sai = True
    If Not IsMissing(SelectAllItems) Then
        sai = SelectAllItems
    End If
    SetMousePointer vb6Hourglass
    
    For l = Index To frameCust.UBound
        Select Case l
            Case -1
                If rsOpen Then
                    rsOpen = False
                    rs.Close
                End If
                Set rs = Nothing
                x = "select distinct country_id,country_name from vw_CountryCity order by country_name"
                Set rs = New ADODB.Recordset
                rs.Open x, gConn, adOpenForwardOnly, adLockReadOnly
                rsOpen = True
                lstSel(0).clear
                With rs
                    Do Until .EOF
                        lstSel(0).AddItem ![country_name] & " (" & ![country_id] & ")"
                        .MoveNext
                    Loop
                    If sai Then cmdSelAll_Click 0
                    lstSel(0).ListIndex = 0
                End With
            Case 0
                If rsOpen Then
                    rsOpen = False
                    rs.Close
                End If
                Set rs = Nothing
                x = "select distinct city_id,city_name,country_name from vw_CountryCity"
                w = Load0Selections
                If Len(w) > 0 Then w = " where " & w
                w = w & " order by country_name,city_name"
                x = x & w
                Set rs = New ADODB.Recordset
                rs.Open x, gConn, adOpenForwardOnly, adLockReadOnly
                rsOpen = True
                lstSel(1).clear
                With rs
                    Do Until .EOF
                        lstSel(1).AddItem ![country_name] & " / " & ![city_name] & " (" & ![city_id] & ")"
                        .MoveNext
                    Loop
                    If sai Then cmdSelAll_Click 1
                    lstSel(1).ListIndex = 0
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
    
    w = Load0Selections
    w1 = Load1Selections
    If Len(w) > 0 And Len(w1) > 0 Then
        w = w & " and " & w1
    Else
        If Len(w1) > 0 Then w = w1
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
                If lstSel(0).Selected(i) Then
                    If w <> "" Then w = w & ","
                    w = w & UnpackRecID(lstSel(0).List(i))
                End If
            Next i
            w = "country_id in (" & w & ")"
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
                If lstSel(1).Selected(i) Then
                    If w <> "" Then w = w & ","
                    w = w & UnpackRecID(lstSel(1).List(i))
                End If
            Next i
            w = "city_id in (" & w & ")"
        End If
    End With
    
    Load1Selections = w
    
End Function
Private Function GetSelectionList(selIdx As Integer) As String
    
    Dim i   As Integer
    Dim c   As Integer
    Dim x   As String
    Dim p   As Long
    
    c = 0
    x = ""
    For i = 0 To lstSel(selIdx).ListCount - 1
        If lstSel(selIdx).Selected(i) Then
            If c > 0 Then x = x & vbTab
            If selIdx = 0 Then
                x = x & UnpackRecKey(lstSel(selIdx).List(i))
            Else
                p = InStr(1, lstSel(selIdx).List(i), "/")
                x = x & UnpackRecKey(Trim$(Right$(lstSel(selIdx).List(i), Len(lstSel(selIdx).List(i)) - p)))
            End If
            c = c + 1
        End If
    Next i
    GetSelectionList = x
End Function
Private Function GetSelectionListKey(selIdx As Integer) As String
    
    Dim i   As Integer
    Dim c   As Integer
    Dim x   As String
    Dim p   As Long
    Dim state   As Long
    
    c = 0
    x = ""
'    For i = 0 To lstSel(selIdx).ListCount - 1
'        If lstSel(selIdx).Selected(i) Then
'            If c > 0 Then x = x & vbTab
'            If selIdx = 0 Then
'                x = x & UnpackRecID(lstSel(selIdx).List(i))
'            Else
'                p = InStr(1, lstSel(selIdx).List(i), "/")
'                x = x & UnpackRecID(Trim$(Right$(lstSel(selIdx).List(i), Len(lstSel(selIdx).List(i)) - p)))
'            End If
'            c = c + 1
'        End If
'    Next i

    x = "0" & vbTab
    For i = 0 To lstSel(selIdx).ListCount - 1
        If lstSel(selIdx).Selected(i) Then
            If selIdx = 0 Then
                state = UnpackRecID(lstSel(selIdx).List(i))
            Else
                p = InStr(1, lstSel(selIdx).List(i), "/")
                state = UnpackRecID(Trim$(Right$(lstSel(selIdx).List(i), Len(lstSel(selIdx).List(i)) - p)))
            End If
            If state <> 0 Then x = x & state & vbTab
        End If
    Next i

    If Len(x) > 0 Then x = mId(x, 1, Len(x) - 1)
    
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


