VERSION 5.00
Begin VB.UserControl ctlGetIndCust 
   ClientHeight    =   5550
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   8310
   ScaleHeight     =   5550
   ScaleWidth      =   8310
   Begin VB.CheckBox chkUse 
      Caption         =   "Check1"
      Height          =   255
      Index           =   8
      Left            =   120
      TabIndex        =   34
      Top             =   2950
      Width           =   255
   End
   Begin VB.ComboBox cmbState 
      Height          =   315
      Left            =   1800
      TabIndex        =   33
      Top             =   2950
      Width           =   3135
   End
   Begin VB.ComboBox cmbCountry 
      Height          =   315
      Left            =   1800
      TabIndex        =   31
      Top             =   2640
      Width           =   3135
   End
   Begin VB.CheckBox chkUse 
      Caption         =   "Check1"
      Height          =   255
      Index           =   7
      Left            =   120
      TabIndex        =   30
      Top             =   2640
      Width           =   255
   End
   Begin VB.CheckBox chkUse 
      Caption         =   "Check1"
      Height          =   255
      Index           =   6
      Left            =   120
      TabIndex        =   28
      Top             =   2340
      Width           =   255
   End
   Begin VB.ComboBox cmbAType 
      Height          =   315
      Left            =   1800
      TabIndex        =   27
      Top             =   2340
      Width           =   3135
   End
   Begin VB.CheckBox chkUse 
      Caption         =   "Check1"
      Height          =   255
      Index           =   5
      Left            =   120
      TabIndex        =   25
      Top             =   2030
      Width           =   255
   End
   Begin VB.ComboBox cmbChain 
      Height          =   315
      Left            =   1800
      TabIndex        =   24
      Top             =   2030
      Width           =   3135
   End
   Begin VB.CommandButton cmdClearSel 
      Caption         =   "Clear Selections"
      Height          =   615
      Left            =   3840
      TabIndex        =   23
      Top             =   4560
      Width           =   1095
   End
   Begin VB.CommandButton cmdAddSel 
      Caption         =   "Add to List"
      Height          =   375
      Left            =   3840
      TabIndex        =   21
      Top             =   4080
      Width           =   1095
   End
   Begin VB.ListBox lstFound 
      ForeColor       =   &H00800000&
      Height          =   2010
      Left            =   120
      MultiSelect     =   2  'Extended
      TabIndex        =   20
      Top             =   3480
      Width           =   3615
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "Search"
      Height          =   375
      Left            =   3840
      TabIndex        =   19
      Top             =   3480
      Width           =   1095
   End
   Begin VB.TextBox txtConnString 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   4440
      TabIndex        =   18
      Top             =   3600
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.TextBox txtWhere 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   3840
      TabIndex        =   17
      Top             =   3840
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.ComboBox cmbMkt 
      Height          =   315
      Left            =   1800
      TabIndex        =   16
      Top             =   1720
      Width           =   3135
   End
   Begin VB.CheckBox chkUse 
      Caption         =   "Check1"
      Height          =   255
      Index           =   4
      Left            =   120
      TabIndex        =   15
      Top             =   1720
      Width           =   255
   End
   Begin VB.ComboBox cmbType 
      Height          =   315
      Left            =   1800
      TabIndex        =   13
      Top             =   1410
      Width           =   3135
   End
   Begin VB.CheckBox chkUse 
      Caption         =   "Check1"
      Height          =   255
      Index           =   3
      Left            =   120
      TabIndex        =   12
      Top             =   1410
      Width           =   255
   End
   Begin VB.TextBox txtPostal 
      Height          =   315
      Left            =   1800
      TabIndex        =   10
      Top             =   1100
      Width           =   3135
   End
   Begin VB.CheckBox chkUse 
      Caption         =   "Check1"
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   9
      Top             =   1100
      Width           =   255
   End
   Begin VB.TextBox txtPhone 
      Height          =   315
      Left            =   1800
      TabIndex        =   7
      Top             =   790
      Width           =   3135
   End
   Begin VB.CheckBox chkUse 
      Caption         =   "Check1"
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   6
      Top             =   790
      Width           =   255
   End
   Begin VB.TextBox txtName 
      Height          =   315
      Left            =   1800
      TabIndex        =   4
      Top             =   480
      Width           =   3135
   End
   Begin VB.CheckBox chkUse 
      Caption         =   "Check1"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   3
      Top             =   480
      Width           =   255
   End
   Begin VB.ListBox lstCustSel 
      ForeColor       =   &H00008000&
      Height          =   4935
      Left            =   5160
      TabIndex        =   0
      Top             =   480
      Width           =   3015
   End
   Begin VB.Label Label1 
      Caption         =   "State"
      Height          =   255
      Index           =   10
      Left            =   600
      TabIndex        =   35
      Top             =   2950
      Width           =   975
   End
   Begin VB.Label Label1 
      Caption         =   "Country"
      Height          =   255
      Index           =   9
      Left            =   600
      TabIndex        =   32
      Top             =   2640
      Width           =   975
   End
   Begin VB.Label Label1 
      Caption         =   "Agent Type"
      Height          =   255
      Index           =   8
      Left            =   600
      TabIndex        =   29
      Top             =   2340
      Width           =   975
   End
   Begin VB.Label Label1 
      Caption         =   "Chain"
      Height          =   255
      Index           =   7
      Left            =   600
      TabIndex        =   26
      Top             =   2030
      Width           =   975
   End
   Begin VB.Label Label1 
      Caption         =   "Specific Customer Search Fields"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   6
      Left            =   600
      TabIndex        =   22
      Top             =   120
      Width           =   3255
   End
   Begin VB.Line Line2 
      X1              =   120
      X2              =   5040
      Y1              =   3360
      Y2              =   3360
   End
   Begin VB.Label Label1 
      Caption         =   "Market"
      Height          =   255
      Index           =   5
      Left            =   600
      TabIndex        =   14
      Top             =   1720
      Width           =   975
   End
   Begin VB.Label Label1 
      Caption         =   "Cust Type"
      Height          =   255
      Index           =   4
      Left            =   600
      TabIndex        =   11
      Top             =   1410
      Width           =   975
   End
   Begin VB.Label Label1 
      Caption         =   "Postal"
      Height          =   255
      Index           =   3
      Left            =   600
      TabIndex        =   8
      Top             =   1100
      Width           =   975
   End
   Begin VB.Label Label1 
      Caption         =   "Phone"
      Height          =   255
      Index           =   2
      Left            =   600
      TabIndex        =   5
      Top             =   790
      Width           =   975
   End
   Begin VB.Line Line1 
      X1              =   5040
      X2              =   5040
      Y1              =   120
      Y2              =   5400
   End
   Begin VB.Label Label1 
      Caption         =   "Name"
      Height          =   255
      Index           =   1
      Left            =   600
      TabIndex        =   2
      Top             =   480
      Width           =   975
   End
   Begin VB.Label Label1 
      Caption         =   "Selections"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   0
      Left            =   5160
      TabIndex        =   1
      Top             =   120
      Width           =   2055
   End
End
Attribute VB_Name = "ctlGetIndCust"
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
Property Get GetSelectedCustomers() As String
    GetSelectedCustomers = GetSelectionList
End Property
Property Get GetSelectedCustomersKey() As String
    GetSelectedCustomersKey = GetSelectionListKey
End Property
Property Get GetSelectionCount() As Long
    GetSelectionCount = lstCustSel.ListCount
End Property

Private Sub cmbCountry_Click()
    LoadStates
End Sub
Private Sub cmdAddSel_Click()
    AddSelections
    UpdateWhere
End Sub
Private Sub cmdClearSel_Click()
    lstCustSel.clear
    UpdateWhere
End Sub
Private Sub cmdSearch_Click()
    ShowCustomers
End Sub
Private Sub lstCustSel_DblClick()
    With lstCustSel
        If .ListCount > 0 Then .RemoveItem .ListIndex
    End With
    UpdateWhere
End Sub
Private Sub UserControl_Initialize()
    Dim i As Integer
    
    lstCustSel.clear
    With chkUse
        For i = .LBound To .UBound
            chkUse(i) = 0
        Next i
    End With
    fLoading = True
    If Len(txtConnString) > 0 Then
        LoadCustTypes
        LoadCustMarkets
        LoadCustChains
        LoadAgencyTypes
        LoadCountries
    End If
    fLoading = False
End Sub
Private Sub ShowCustomers()

    Dim X           As String
    Dim i           As Integer
    Dim osp         As VB6MousePointer
    Dim sc          As Long
    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    
    On Error GoTo SC_ERR
    
    osp = GetMousePointer
    lstFound.clear
    sc = 0
    With chkUse
        For i = .LBound To .UBound
            If chkUse(i) = 1 Then sc = sc + 1
        Next i
    End With
    If sc < 1 Then
        MsgBox "Search criteria not entered.", vbInformation, GetAppTitle
        GoTo SC_END
    End If
    
    sc = 0
    X = "select name,customer_id from customer where "
    If chkUse(0) = 1 Then
        If sc > 0 Then X = X & " and "
        X = X & "name like '" & FixQuote(txtName) & "%'"
        sc = sc + 1
    End If
    If chkUse(1) = 1 Then
        If sc > 0 Then X = X & " and "
        X = X & "phone_1 like '" & FixQuote(txtPhone) & "%'"
        sc = sc + 1
    End If
    If chkUse(2) = 1 Then
        If sc > 0 Then X = X & " and "
        X = X & "zip like '" & FixQuote(txtPostal) & "%'"
        sc = sc + 1
    End If
    If chkUse(3) = 1 Then
        If sc > 0 Then X = X & " and "
        X = X & "customer_code =" & UnpackRecID(cmbType)
        sc = sc + 1
    End If
    If chkUse(4) = 1 Then
        If sc > 0 Then X = X & " and "
        X = X & "market_code =" & UnpackRecID(cmbMkt)
        sc = sc + 1
    End If
    If chkUse(5) = 1 Then
        If sc > 0 Then X = X & " and "
        X = X & "agency_chain_code =" & UnpackRecID(cmbChain)
        sc = sc + 1
    End If
    If chkUse(6) = 1 Then
        If sc > 0 Then X = X & " and "
        X = X & "agency_code =" & UnpackRecID(cmbAType)
        sc = sc + 1
    End If
    If chkUse(7) = 1 Then
        If sc > 0 Then X = X & " and "
        X = X & "country_id = " & UnpackRecID(cmbCountry)
        sc = sc + 1
    End If
    If chkUse(8) = 1 Then
        If sc > 0 Then X = X & " and "
        X = X & "state_id = " & UnpackRecID(cmbState)
        sc = sc + 1
    End If
    SetMousePointer vb6Hourglass
    
    Set rs = New ADODB.Recordset
    rs.Open X, gConn, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs
        Do Until .EOF
            lstFound.AddItem ![Name] & " (" & ![customer_id] & ")"
            .MoveNext
        Loop
    End With
    
SC_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
SC_ERR:
    MsgBox Err.Description, vbCritical, "Error: " & Err.Number
    GoTo SC_END
End Sub
Private Sub AddSelections()
    Dim i   As Integer
    Dim j   As Integer
    Dim k   As Integer
    With lstFound
        For i = 0 To .ListCount - 1
            If .Selected(i) Then
                k = 0
                j = 0
                Do Until j > lstCustSel.ListCount - 1 Or k > 0
                    If .List(i) = lstCustSel.List(j) Then
                        k = 1
                    Else
                        j = j + 1
                    End If
                Loop
                If k > 0 Then
                    MsgBox "Customer " & .List(i) & vbCrLf & "has already been selected.", vbInformation, GetAppTitle
                Else
                    lstCustSel.AddItem .List(i)
                End If
                .Selected(i) = False
            End If
        Next i
    End With
End Sub
Private Sub UpdateWhere()
    Dim i   As Integer
    Dim c   As Integer
    Dim X   As String
    
    c = 0
    X = ""
    With lstCustSel
        For i = 0 To .ListCount - 1
            If c > 0 Then X = X & ","
            X = X & UnpackRecID(.List(i))
            c = c + 1
        Next i
    End With
    If c > 0 Then X = "customer_id in (" & X & ")"
    txtWhere = X
End Sub
Private Sub LoadCustTypes()

    Dim X           As String
    Dim i           As Integer
    Dim osp         As VB6MousePointer
    Dim sc          As Long
    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    
    On Error GoTo LCT_ERR
    
    osp = GetMousePointer
    cmbType.clear
    X = "select * from vwLK_CUSTOMER order by description"
    SetMousePointer vb6Hourglass
    
    Set rs = New ADODB.Recordset
    rs.Open X, gConn, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs
        cmbType.AddItem "{Undefined} (0)"
        Do Until .EOF
            cmbType.AddItem ![Description] & " (" & ![id] & ")"
            .MoveNext
        Loop
    End With
    
LCT_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LCT_ERR:
    MsgBox Err.Description, vbCritical, "Error: " & Err.Number
    GoTo LCT_END
End Sub
Private Sub LoadCustMarkets()

    Dim X           As String
    Dim i           As Integer
    Dim osp         As VB6MousePointer
    Dim sc          As Long
    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    
    On Error GoTo LCM_ERR
    
    osp = GetMousePointer
    cmbMkt.clear
    X = "select * from vwLK_CUSTOMER_MARKET order by description"
    SetMousePointer vb6Hourglass
    
    Set rs = New ADODB.Recordset
    rs.Open X, gConn, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs
        cmbMkt.AddItem "{Undefined} (0)"
        Do Until .EOF
            cmbMkt.AddItem ![Description] & " (" & ![id] & ")"
            .MoveNext
        Loop
    End With
    
LCM_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LCM_ERR:
    MsgBox Err.Description, vbCritical, "Error: " & Err.Number
    GoTo LCM_END
End Sub
Private Sub LoadCustChains()

    Dim X           As String
    Dim i           As Integer
    Dim osp         As VB6MousePointer
    Dim sc          As Long
    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    
    On Error GoTo LCM_ERR
    
    osp = GetMousePointer
    cmbChain.clear
    X = "select * from vwLK_AGENCY_CHAIN order by description"
    SetMousePointer vb6Hourglass
    
    Set rs = New ADODB.Recordset
    rs.Open X, gConn, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs
        cmbChain.AddItem "{Undefined} (0)"
        Do Until .EOF
            cmbChain.AddItem ![Description] & " (" & ![id] & ")"
            .MoveNext
        Loop
    End With
    
LCM_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LCM_ERR:
    MsgBox Err.Description, vbCritical, "Error: " & Err.Number
    GoTo LCM_END
End Sub
Private Sub LoadAgencyTypes()

    Dim X           As String
    Dim i           As Integer
    Dim osp         As VB6MousePointer
    Dim sc          As Long
    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    
    On Error GoTo LCM_ERR
    
    osp = GetMousePointer
    cmbAType.clear
    X = "select * from vwLK_AGENT_TYPE order by description"
    SetMousePointer vb6Hourglass
    
    Set rs = New ADODB.Recordset
    rs.Open X, gConn, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs
        cmbAType.AddItem "{Undefined} (0)"
        Do Until .EOF
            cmbAType.AddItem ![Description] & " (" & ![id] & ")"
            .MoveNext
        Loop
    End With
    
LCM_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LCM_ERR:
    MsgBox Err.Description, vbCritical, "Error: " & Err.Number
    GoTo LCM_END
End Sub
Private Sub LoadCountries()
    Dim X           As String
    Dim i           As Integer
    Dim osp         As VB6MousePointer
    Dim sc          As Long
    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    
    On Error GoTo LCM_ERR
    
    osp = GetMousePointer
    cmbCountry.clear
    X = "select distinct country_id, " & _
        "country_name from vw_CountryState " & _
        "order by country_name"

    SetMousePointer vb6Hourglass
    
    Set rs = New ADODB.Recordset
    rs.Open X, gConn, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs
        Do Until .EOF
            cmbCountry.AddItem ![country_name] & " (" & ![country_id] & ")"
            .MoveNext
        Loop
    End With
    
LCM_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LCM_ERR:
    MsgBox Err.Description, vbCritical, "Error: " & Err.Number
    GoTo LCM_END
End Sub
Private Sub LoadStates()
    Dim X           As String
    Dim i           As Integer
    Dim osp         As VB6MousePointer
    Dim sc          As Long
    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    
    On Error GoTo LCM_ERR
    
    osp = GetMousePointer
    cmbState.clear
    X = "select distinct state_id,state_name " & _
        "from vw_CountryState " & _
        "where country_id=" & UnpackRecID(cmbCountry) & _
        " order by state_name"

    SetMousePointer vb6Hourglass
    
    Set rs = New ADODB.Recordset
    rs.Open X, gConn, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs
        Do Until .EOF
            cmbState.AddItem ![state_name] & " (" & ![state_id] & ")"
            .MoveNext
        Loop
    End With
    
LCM_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LCM_ERR:
    MsgBox Err.Description, vbCritical, "Error: " & Err.Number
    GoTo LCM_END
End Sub
Private Function GetSelectionList() As String
    
    Dim i   As Integer
    Dim c   As Integer
    Dim X   As String
    
    c = 0
    X = ""
    For i = 0 To lstCustSel.ListCount - 1
        'If lstCustSel.selected(i) Then
            If c > 0 Then X = X & vbTab
            X = X & UnpackRecKey(lstCustSel.List(i))
            c = c + 1
        'End If
    Next i
    GetSelectionList = X
End Function
Private Function GetSelectionListKey() As String
    
    Dim i   As Integer
    Dim c   As Integer
    Dim X   As String
    
    c = 0
    X = ""
    For i = 0 To lstCustSel.ListCount - 1
        'If lstCustSel.selected(i) Then
            If c > 0 Then X = X & vbTab
            X = X & UnpackRecID(lstCustSel.List(i))
            c = c + 1
        'End If
    Next i
    GetSelectionListKey = X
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
    UnpackRecKey = r
    
End Function
Private Sub UserControl_Resize()
    Dim w       As Long
    On Error Resume Next
    w = width
    If w > Line1.x1 Then
        lstCustSel.width = w - (Line1.x1 + 150)
        lstCustSel.height = height - (lstCustSel.Top + 150)
    End If
    lstFound.height = height - (lstFound.Top + 150)
    Line1.y2 = height - (Line1.y1 + 150)
End Sub
