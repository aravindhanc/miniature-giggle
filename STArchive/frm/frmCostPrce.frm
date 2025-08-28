VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmCostPrce 
   Caption         =   "Cost/Price"
   ClientHeight    =   4665
   ClientLeft      =   3570
   ClientTop       =   1830
   ClientWidth     =   7485
   Icon            =   "frmCostPrce.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   4665
   ScaleWidth      =   7485
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   6165
      Top             =   2415
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSFlexGridLib.MSFlexGrid flexGrid 
      Height          =   2415
      Left            =   120
      TabIndex        =   11
      Top             =   2160
      Width           =   7215
      _ExtentX        =   12726
      _ExtentY        =   4260
      _Version        =   393216
   End
   Begin VB.Frame Frame1 
      Caption         =   "Search Options"
      Height          =   1935
      Left            =   150
      TabIndex        =   0
      Top             =   75
      Width           =   7215
      Begin VB.TextBox RemDisplay 
         Height          =   285
         Left            =   2820
         TabIndex        =   25
         Text            =   "Text1"
         Top             =   105
         Visible         =   0   'False
         Width           =   270
      End
      Begin VB.Frame frameOpt 
         Height          =   975
         Index           =   1
         Left            =   120
         TabIndex        =   14
         Top             =   840
         Width           =   6975
         Begin VB.CheckBox Raw 
            Caption         =   "Raw Grid"
            Height          =   255
            Left            =   5400
            TabIndex        =   24
            Top             =   240
            Width           =   1095
         End
         Begin VB.TextBox FareBasis 
            Height          =   285
            Left            =   3960
            Locked          =   -1  'True
            TabIndex        =   20
            Top             =   240
            Width           =   1215
         End
         Begin VB.TextBox PPTR 
            Height          =   285
            Index           =   1
            Left            =   120
            Locked          =   -1  'True
            TabIndex        =   19
            Top             =   240
            Width           =   2295
         End
         Begin VB.TextBox CPType 
            BackColor       =   &H80000004&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   285
            Left            =   120
            Locked          =   -1  'True
            TabIndex        =   16
            Text            =   "FormatMode"
            Top             =   600
            Width           =   3495
         End
         Begin VB.TextBox TMsg 
            BackColor       =   &H80000004&
            BorderStyle     =   0  'None
            ForeColor       =   &H00000000&
            Height          =   285
            Left            =   3840
            Locked          =   -1  'True
            TabIndex        =   15
            Text            =   "TMsg"
            Top             =   600
            Width           =   3015
         End
         Begin VB.Label lblLabels 
            Caption         =   "FareBasis"
            Height          =   255
            Index           =   6
            Left            =   3120
            TabIndex        =   21
            Top             =   240
            Width           =   855
         End
      End
      Begin VB.Frame frameOpt 
         Caption         =   "Selection Options"
         Height          =   975
         Index           =   0
         Left            =   480
         TabIndex        =   17
         Top             =   1080
         Width           =   6975
         Begin VB.ListBox listSel 
            Columns         =   5
            Height          =   645
            Left            =   120
            TabIndex        =   18
            Top             =   240
            Width           =   6735
         End
      End
      Begin VB.CommandButton cmdList 
         Caption         =   "Search"
         Height          =   255
         Left            =   3120
         TabIndex        =   23
         Top             =   480
         Width           =   975
      End
      Begin VB.TextBox PPTR 
         Alignment       =   2  'Center
         BackColor       =   &H80000004&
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
         Height          =   195
         Index           =   2
         Left            =   2400
         Locked          =   -1  'True
         TabIndex        =   22
         Top             =   240
         Width           =   1815
      End
      Begin VB.OptionButton optCP 
         Caption         =   "Price"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   13
         Top             =   480
         Width           =   975
      End
      Begin VB.OptionButton optCP 
         Caption         =   "Cost"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   12
         Top             =   240
         Width           =   975
      End
      Begin VB.TextBox PPTR 
         Height          =   285
         Index           =   0
         Left            =   1200
         TabIndex        =   5
         Top             =   480
         Width           =   1815
      End
      Begin VB.TextBox EffFrom 
         Height          =   285
         Left            =   4320
         TabIndex        =   4
         Top             =   480
         Width           =   1215
      End
      Begin VB.TextBox Curr 
         Height          =   285
         Left            =   5520
         TabIndex        =   3
         Top             =   480
         Width           =   615
      End
      Begin VB.TextBox Tariff 
         Height          =   285
         Left            =   6120
         TabIndex        =   2
         Top             =   480
         Width           =   495
      End
      Begin VB.TextBox Comm 
         Height          =   285
         Left            =   6600
         TabIndex        =   1
         Top             =   480
         Width           =   495
      End
      Begin VB.Label lblLabels 
         Caption         =   "Record Pointer"
         Height          =   255
         Index           =   1
         Left            =   1200
         TabIndex        =   10
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label lblLabels 
         Caption         =   "Effective From"
         Height          =   255
         Index           =   2
         Left            =   4320
         TabIndex        =   9
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label lblLabels 
         Caption         =   "Curr"
         Height          =   255
         Index           =   3
         Left            =   5520
         TabIndex        =   8
         Top             =   240
         Width           =   495
      End
      Begin VB.Label lblLabels 
         Caption         =   "Tariff"
         Height          =   255
         Index           =   4
         Left            =   6120
         TabIndex        =   7
         Top             =   240
         Width           =   495
      End
      Begin VB.Label lblLabels 
         Caption         =   "Comm"
         Height          =   255
         Index           =   5
         Left            =   6600
         TabIndex        =   6
         Top             =   240
         Width           =   495
      End
   End
End
Attribute VB_Name = "frmCostPrce"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim lvCPMode            As String
Dim lvListType          As Integer
Const lcListType_NONE   As Integer = 0
Const lcListType_PPTR   As Integer = 1
Const lcListType_EDATE  As Integer = 2
Const lcListType_CURR   As Integer = 3
Const lcListType_TARIFF As Integer = 4
Const lcListType_COMM   As Integer = 5

Private Sub cmdList_Click()
    Dim X       As String
    X = Me.PPTR(0)
    If Right$(X, 1) <> "%" Then X = X & "%"
    SetOptSelVis True
    UpdatePPTR lvCPMode, X
End Sub
Private Sub Form_Load()
     
    On Error GoTo FL_ERR
    
    Me.TMsg = ""
    Me.CPType = ""
    Me.frameOpt(0).Top = Me.frameOpt(1).Top
    Me.frameOpt(0).Left = Me.frameOpt(1).Left
    SetOptSelVis True
    Exit Sub
FL_ERR:
    Ehandler Err.Number, Err.Description
    Unload Me
End Sub
Private Sub Form_Resize()
    On Error Resume Next
    If Me.width < 7545 Then Me.width = 7545
    If Me.height < 5040 Then Me.height = 5040
    Me.flexGrid.width = Me.width - 400
    Me.flexGrid.height = Me.height - (Me.flexGrid.Top + 750)
End Sub
Private Sub Form_Unload(Cancel As Integer)
    SetMousePointer vb6Default
End Sub
Private Sub SetOptSelVis(setVis As Boolean)
    If Not setVis Then
        Me.frameOpt(1).Visible = True
        Me.frameOpt(0).Visible = False
    Else
        Me.frameOpt(1).Visible = False
        Me.frameOpt(0).Visible = True
    End If
End Sub
Private Sub UpdatePPTR(CPType As String, kLike As String)
    
    Dim tmpS                As String
    Dim adoTRS              As Recordset
    
    lvListType = lcListType_NONE
    
    On Error GoTo UP_ERR
    
    Me.PPTR(1) = ""
    Me.listSel.clear
    If kLike = "*" Then GoTo UP_END
    
    SetMousePointer vb6Hourglass

    tmpS = "SELECT CostPrice.PPTR " & _
            "FROM CostPrice " & _
            "WHERE " & _
            "CostPrice.PPTR Like '" & FixQuote(kLike) & "' And " & _
            "CostPrice.CPType='" & lvCPMode & "' " & _
            "GROUP BY CostPrice.PPTR"
    Set adoTRS = New ADODB.Recordset
    adoTRS.Open tmpS, gSTDB, adOpenForwardOnly, adLockReadOnly
    With adoTRS
        Do Until .EOF
            Me.listSel.AddItem ![PPTR]
            .MoveNext
        Loop
    End With
    SetMousePointer vb6Normal
    adoTRS.Close
    Set adoTRS = Nothing
    lvListType = lcListType_PPTR
    If Me.listSel.ListCount = 1 Then
        Me.PPTR(2) = Me.listSel.List(0)
        Me.PPTR(1) = Me.listSel.List(0)
        UpdateEffDate Me.listSel.List(0)
    Else
        SetOptSelVis True
        UpdateEffDate ""
    End If
    
UP_END:
    SetMousePointer vb6Normal
    Exit Sub
    
UP_ERR:
    Ehandler Err.Number, Err.Description
    GoTo UP_END
    
End Sub
Private Sub UpdateEffDate(PPTR As String)

    Dim tmpS        As String
    Dim adoTRS      As Recordset
    
    
    On Error GoTo UED_ERR
    Me.EffFrom = ""
    Me.CPType = ""
    Me.FareBasis = ""
    If Len(PPTR) < 1 Then GoTo UED_END
    
    Me.listSel.clear
    tmpS = "SELECT CostPrice.EffFrom FROM " & _
        "CostPrice WHERE " & _
        "CostPrice.CPType='" & lvCPMode & "' And " & _
        "CostPrice.PPTR='" & PPTR & "' " & _
        "GROUP BY CostPrice.EffFrom "
    SetMousePointer vb6Hourglass
    Set adoTRS = New ADODB.Recordset
    adoTRS.Open tmpS, gSTDB, adOpenForwardOnly, adLockReadOnly
    With adoTRS
        Do Until .EOF
            Me.listSel.AddItem ![EffFrom]
            .MoveNext
        Loop
    End With
    adoTRS.Close
    Set adoTRS = Nothing
    lvListType = lcListType_EDATE
    If Me.listSel.ListCount = 1 Then
        Me.EffFrom = Me.listSel.List(0)
        UpdateCurr PPTR, Me.listSel.List(0)
    Else
        SetOptSelVis True
        UpdateCurr PPTR, "xyzzy789^33"
    End If
UED_END:
    SetMousePointer vb6Normal
    Exit Sub
    
UED_ERR:
    Ehandler Err.Number, Err.Description
    GoTo UED_END

End Sub
Private Sub UpdateCurr(PPTR As String, effDate As Date)
    Dim tmpS        As String
    Dim adoTRS      As Recordset
    
    On Error GoTo UC_ERR
    Me.Curr = ""
    Me.CPType = ""
    Me.FareBasis = ""
    Me.Tariff = ""
    
    Me.listSel.clear
    SetMousePointer vb6Hourglass
    tmpS = "SELECT CostPrice.Curr FROM " & _
        "CostPrice WHERE " & _
        "CostPrice.CPType='" & lvCPMode & "' And " & _
        "CostPrice.PPTR='" & PPTR & "' And " & _
        "CostPrice.EffFrom='" & Format(EffFrom, "yyyy-mm-dd") & "' " & _
        "GROUP BY CostPrice.Curr "
    Set adoTRS = New ADODB.Recordset
    adoTRS.Open tmpS, gSTDB, adOpenForwardOnly, adLockReadOnly
    With adoTRS
        Do Until .EOF
            Me.listSel.AddItem NullToS(![Curr])
            .MoveNext
        Loop
    End With
    adoTRS.Close
    Set adoTRS = Nothing
    lvListType = lcListType_CURR
    If Me.listSel.ListCount = 1 Then
        Me.Curr = Me.listSel.List(0)
        UpdateTariff PPTR, EffFrom, Me.listSel.List(0)
    Else
        SetOptSelVis True
        UpdateTariff PPTR, EffFrom, "xyzzy789^33"
    End If
UC_END:
    SetMousePointer vb6Normal
    Exit Sub
UC_ERR:
    Ehandler Err.Number, Err.Description
End Sub
Private Sub UpdateTariff(PPTR As String, _
            effDate As Date, currCode As String)
    Dim tmpS        As String
    Dim adoTRS       As Recordset
    
    On Error GoTo UT_ERR
    Me.CPType = ""
    Me.FareBasis = ""
    Me.Tariff = ""
    Me.listSel.clear
    tmpS = "SELECT CostPrice.Tariff FROM " & _
        "CostPrice WHERE " & _
        "CostPrice.CPType='" & lvCPMode & "' And " & _
        "CostPrice.PPTR='" & PPTR & "' And " & _
        "CostPrice.EffFrom='" & Format(EffFrom, "yyyy-mm-dd") & "' And " & _
        "CostPrice.Curr='" & currCode & "' " & _
        "GROUP BY CostPrice.Tariff "
    SetMousePointer vb6Hourglass
    Set adoTRS = New ADODB.Recordset
    adoTRS.Open tmpS, gSTDB, adOpenForwardOnly, adLockReadOnly
    With adoTRS
        Do Until .EOF
            Me.listSel.AddItem NullToS(![Tariff])
            .MoveNext
        Loop
    End With
    adoTRS.Close
    Set adoTRS = Nothing
    lvListType = lcListType_TARIFF
    If Me.listSel.ListCount = 1 Then
        Me.Tariff = Me.listSel.List(0)
        UpdateComm PPTR, EffFrom, currCode, Me.listSel.List(0)
    Else
        SetOptSelVis True
        UpdateComm PPTR, EffFrom, currCode, "xyzzy789^33"
    End If
UT_END:
    SetMousePointer vb6Normal
    Exit Sub
    
UT_ERR:
    Ehandler Err.Number, Err.Description
End Sub
Private Sub UpdateComm(PPTR As String, _
            effDate As Date, currCode As String, tariffC As String)
    Dim tmpS        As String
    Dim adoTRS      As Recordset
    
    On Error GoTo UC_ERR
    
    Me.CPType = ""
    Me.Comm = ""
    Me.FareBasis = ""
    Me.listSel.clear
    tmpS = "SELECT CostPrice.CommCode FROM " & _
        "CostPrice WHERE " & _
        "CostPrice.CPType='" & lvCPMode & "' And " & _
        "CostPrice.PPTR='" & PPTR & "' And " & _
        "CostPrice.EffFrom='" & Format(EffFrom, "yyyy-mm-dd") & "' And " & _
        "CostPrice.Curr='" & currCode & "' And " & _
        "CostPrice.Tariff='" & tariffC & "' " & _
        "GROUP BY CostPrice.CommCode"
    SetMousePointer vb6Hourglass
    Set adoTRS = New ADODB.Recordset
    adoTRS.Open tmpS, gSTDB, adOpenForwardOnly, adLockReadOnly
    With adoTRS
        Do Until .EOF
            Me.listSel.AddItem NullToS(![CommCode])
            .MoveNext
        Loop
    End With
    adoTRS.Close
    Set adoTRS = Nothing
    lvListType = lcListType_COMM
    If Me.listSel.ListCount = 1 Then
        Me.Comm = Me.listSel.List(0)
        UpdateCPDisplay
    Else
        SetOptSelVis True
        UpdateCPDisplay
    End If
UC_END:
    SetMousePointer vb6Normal
    Exit Sub
UC_ERR:
    Ehandler Err.Number, Err.Description
    GoTo UC_END

End Sub
Private Sub UpdateCPDisplay()
    On Error Resume Next
    Me.flexGrid.clear
    GetCPRecord lvCPMode, Me.PPTR(2), CDate(Me.EffFrom)
    Me.CPType = Trim$(GCPDesc) & " (" & GCPFormat & ")"
    LoadFlexGrid
    SetOptSelVis False
End Sub
Private Sub GetCPRecord(CPType As String, _
                PPTR As String, effD As Date)

    Dim rs      As Recordset
    Dim X       As String
    Dim y       As String
    Dim rsOpen  As Boolean
    Dim i       As Integer
    Dim p       As Long
    Dim f       As ADODB.Field
    
    On Error GoTo GR_ERR
    
    rsOpen = False
    GCP = ""
    GCPPptr = ""
    GCPType = -1
    GCPCommCode = ""
    GCPCurr = ""
    GCPTariff = ""
    GCPBitFlags = ""
    GCPEffFrom = #1/1/1994#
    GCPFareBasis = ""
    GCPDesc = ""
    GCPFormat = 0
    For i = 0 To GCPMaxAge - 1
        GCPAgeB(i) = 0
    Next i
    For i = 0 To GCPMaxAlloc - 1
        GCPAllocB(i) = ""
    Next i
    For i = 0 To GCPMaxQty - 1
        GCPQtyB(i) = 0
    Next i
    For i = 0 To GCPMaxAmt - 1
        GCPAmt(i) = 0#
    Next i

    X = "SELECT CostPrice.*, " & _
        "tblCPTypes.CPTypeDesc, " & _
        "tblCPTypes.CPFormat " & _
        "FROM CostPrice " & _
        "INNER JOIN tblCPTypes ON " & _
        "CostPrice.PType = tblCPTypes.CPType " & _
        "WHERE " & _
        "CostPrice.CPType='" & CPType & "' AND " & _
        "CostPrice.PPTR='" & PPTR & "' AND " & _
        "CostPrice.EffFrom='" & Format(effD, "yyyy-mm-dd") & "'"
    Set rs = New ADODB.Recordset
    rs.Open X, gSTDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs
        If Not .EOF Then
            On Error Resume Next
            GCP = ![CPType]
            GCPPptr = NullToS(![PPTR])
            GCPType = ![pType]
            GCPCommCode = NullToS(![CommCode])
            GCPCurr = NullToS(![Curr])
            GCPTariff = NullToS(![Tariff])
            GCPBitFlags = NullToS(![BitFlags])
            GCPFareBasis = NullToS(![FBasis])
            GCPEffFrom = ![EffFrom]
            GCPDesc = NullToS(![CPTypeDesc])
            GCPFormat = ![CPFormat]
            X = NullToS(![Alloc])
            For i = 0 To GCPMaxAlloc - 1
                y = ""
                p = 1 + 4 * i
                y = NullToS(mId$(X, p, 4))
                GCPAllocB(i) = y
            Next i
            For Each f In rs.Fields
                X = Left$(f.Name, 3)
                Select Case X
                    Case "Amt"
                        i = CInt(Val(Right$(f.Name, 3)))
                        GCPAmt(i - 1) = f.Value
                    Case "Qty"
                        i = CInt(Val(Right$(f.Name, 2)))
                        GCPQtyB(i - 1) = f.Value
                    Case "Age"
                        i = CInt(Val(Right$(f.Name, 1)))
                        GCPAgeB(i - 1) = f.Value
                End Select
            Next
        End If
    End With
    
GR_END:
    On Error Resume Next
    If rsOpen Then
        rsOpen = False
        rs.Close
        Set rs = Nothing
    End If
    
    Exit Sub
GR_ERR:
    Ehandler Err.Number, Err.Description
    GoTo GR_END
        
End Sub
Private Sub LoadFlexGrid()
    Me.flexGrid.Visible = False
    Me.flexGrid.clear
    Me.TMsg = ""
    Me.FareBasis = GCPFareBasis
    Me.Curr = GCPCurr
    Me.Tariff = GCPTariff
    Me.Comm = GCPCommCode
    Me.PPTR(1) = GCPPptr
    Me.PPTR(2) = GCPPptr
    If Len(Me.PPTR(0)) = 0 Then Me.PPTR(0) = GCPPptr
    Me.EffFrom = GCPEffFrom
    If GCP = "C" Then
        Me.optCP(0) = 1
        Me.optCP(1) = 0
        lvCPMode = "C"
    Else
        Me.optCP(0) = 0
        Me.optCP(1) = 1
        lvCPMode = "P"
    End If
    SetOptSelVis False
    
    If Me.Raw Then
        loadRawGrid
    Else
        Select Case GCPType
            Case 1, 2, 3, 4, 5
                LoadForm01
            Case 6, 7
                LoadForm02
            Case 8, 9
                LoadForm03
            Case 10
                LoadForm04
            Case 11, 12, 13
                LoadForm05
            Case 14, 15, 16, 17
                LoadForm06
            Case 18
                LoadForm07
            Case 19
                LoadForm08
            Case 20
                LoadForm09
            Case 21, 22, 23, 24
                LoadForm10
            Case 25
                LoadForm11
        End Select
    End If
End Sub
Private Sub LoadForm01()
    With Me.flexGrid
        .Cols = 2
        .Rows = 2
        .FixedCols = 0
        .TextArray(NAX(0, 0)) = "Amount"
        .TextArray(NAX(1, 0)) = "Tax"
        .TextArray(NAX(0, 1)) = GCPAmt(0)
        .TextArray(NAX(1, 1)) = GCPAmt(1)
        .FixedCols = 1
        .FixedRows = 1
    End With
    Me.flexGrid.Visible = True
    Me.Refresh
End Sub
Private Sub LoadForm02()
    
    Dim i           As Long
    Dim j           As Long
    Dim k           As Long
    Dim k1          As Long
    Dim r           As Long
    Dim c           As Long
    Dim p           As Integer
    
    On Error GoTo L2_ERR
    
    With Me.flexGrid
        .clear
        .Cols = 1 + GCPMaxAge * 2
        .Rows = 12
        .FixedCols = 0
        .TextArray(NAX(0, 2)) = "Per"
        .TextArray(NAX(0, 3)) = "Day"
        .TextArray(NAX(0, 4)) = "Rate"
        .TextArray(NAX(0, 7)) = "Extra"
        .TextArray(NAX(0, 8)) = "Night"
        .TextArray(NAX(0, 9)) = "Rate"
        .TextArray(NAX(2, 0)) = "Single"
        .TextArray(NAX(3, 0)) = "   Tax"
        .TextArray(NAX(4, 0)) = "Double"
        .TextArray(NAX(5, 0)) = "   Tax"
        .TextArray(NAX(6, 0)) = "Triple"
        .TextArray(NAX(7, 0)) = "   Tax"
        .TextArray(NAX(8, 0)) = "Quad"
        .TextArray(NAX(9, 0)) = "   Tax"
        .TextArray(NAX(10, 0)) = "Five+"
        .TextArray(NAX(11, 0)) = "   Tax"
        For i = 0 To GCPMaxAge - 1
            .TextArray(NAX(1, i + 1)) = GCPAgeB(i)
            .TextArray(NAX(1, i + 1 + GCPMaxAge)) = GCPAgeB(i)
        Next i
        
        p = 0
        For j = 0 To GCPMaxAge - 1  'Actually is an alloc array
            For i = 0 To GCPMaxAge - 1
                r = 2 + i * 2
                For k = 0 To GCPMaxAge - 1
                    c = 1 + k
                    k1 = p + k * 20
                    .TextArray(NAX(r, c)) = GCPAmt(k1)
                    .TextArray(NAX(r + 1, c)) = GCPAmt(k1 + 5)
                    .TextArray(NAX(r, c + GCPMaxAge)) = GCPAmt(k1 + 10)
                    .TextArray(NAX(r + 1, c + GCPMaxAge)) = GCPAmt(k1 + 15)
                Next k
            Next i
            p = p + 1
        Next j
    End With
    Me.flexGrid.FixedCols = 1
    Me.flexGrid.FixedRows = 2
    Me.flexGrid.Visible = True
    Me.Refresh
    Exit Sub
    
L2_ERR:
    Resume Next
    
End Sub
Private Sub LoadForm03()
    NotAvail
End Sub
Private Sub LoadForm04()
    NotAvail
End Sub
Private Sub LoadForm05()
    NotAvail
End Sub
Private Sub LoadForm06()
    NotAvail
End Sub
Private Sub LoadForm07()
    NotAvail
End Sub
Private Sub LoadForm08()
    NotAvail
End Sub
Private Sub LoadForm09()
    NotAvail
End Sub
Private Sub LoadForm10()

    Dim i           As Long
    Dim j           As Long
    Dim k           As Long
    Dim r           As Long
    Dim c           As Long
    Dim p           As Long
    Dim px          As Long
    
    On Error GoTo LF10_ERR
    
    With Me.flexGrid
        .clear
        .Cols = 2 + 7
        .Rows = 1 + GCPMaxTypeTen * 4
        .FixedCols = 0
        .FixedRows = 1
        .clear
        .Visible = True
        .TextArray(NAX(0, 0)) = "Age/Alloc"
        For i = 0 To 7 - 1
            .TextArray(NAX(0, i + 2)) = GCPAllocB(i) & " (" & GCPQtyB(i) & ")"
        Next i
        For i = 0 To GCPMaxType10 - 1
            .TextArray(NAX(1 + i * 4, 0)) = GCPAgeB(i)
        Next i
        c = 1
        For i = 0 To GCPMaxTypeTen - 1
            r = 1 + i * 4
            .TextArray(NAX(r + 0, c)) = "Price"
            .TextArray(NAX(r + 1, c)) = "    Tax"
            .TextArray(NAX(r + 2, c)) = "Extras"
            .TextArray(NAX(r + 3, c)) = "    Tax"
        Next i
        
        For i = 0 To 7 - 1
            For j = 0 To GCPMaxType10 - 1
                p = i + j * 7
                c = 2 + i
                r = 1 + j * 4
                For k = 0 To GCPMaxType10 - 1
                    .TextArray(NAX(r + k, c)) = _
                            GCPAmt(p + k * 28)
                Next k
            Next j
        Next i
        .FixedCols = 2
    End With
    Me.flexGrid.Visible = True
    Me.Refresh
    Exit Sub
LF10_ERR:
    MsgBox Err.Description & " (" & Err.Number & ")", vbInformation, "Error loading type 10 grid."
    Resume Next
    
End Sub
Private Sub LoadForm11()
    NotAvail
End Sub
Private Sub NotAvail()
    Me.TMsg = "Formatting for mode " & GCPFormat & " not available."
    loadRawGrid
End Sub
Private Sub loadRawGrid()
    
    Dim tmpS            As String
    Dim i               As Integer
    Dim r               As Long
    Dim r1              As Long
    Dim c               As Long
    Dim c1              As Long
    Dim p               As Long
    
    On Error GoTo NA_ERR
    
    With Me.flexGrid
        .clear
        .Cols = 11
        .Rows = 11
        .FixedCols = 0
        .clear
        For r = 0 To 9
            .TextArray(NAX(r + 1, 0)) = r
            For c = 0 To 9
                If r = 0 Then
                    .TextArray(NAX(0, c + 1)) = c
                End If
                p = c + r * 10
                .TextArray(NAX(r + 1, c + 1)) = GCPAmt(p)
            Next c
        Next r
        .FixedCols = 1
        .FixedRows = 1
    End With
    
    GoTo NA_END
    
NA_END:
    Me.flexGrid.Visible = True
    Me.Refresh
    Exit Sub
NA_ERR:
    Resume Next
    GoTo NA_END
    
End Sub
Private Function NAX(r As Long, c As Long) As Long
    NAX = c + Me.flexGrid.Cols * r
End Function
Private Sub listSel_Click()
    Dim v       As String
    With Me.listSel
        If .ListIndex > -1 Then
            v = .List(.ListIndex)
            Select Case lvListType
                Case lcListType_PPTR
                    Me.PPTR(2) = v
                    Me.PPTR(1) = v
                    UpdateEffDate Me.PPTR(2)
                Case lcListType_EDATE
                    Me.EffFrom = v
                    UpdateCurr Me.PPTR(2), CDate(Me.EffFrom)
                Case lcListType_CURR
                    Me.Curr = v
                    UpdateTariff Me.PPTR(2), CDate(Me.EffFrom), Me.Curr
                Case lcListType_TARIFF
                    Me.Tariff = v
                    UpdateComm Me.PPTR(2), CDate(Me.EffFrom), Me.Curr, Me.Tariff
                Case lcListType_COMM
                    Me.Comm = v
                    UpdateCPDisplay
            End Select
        End If
    End With
End Sub
Private Sub optCP_Click(Index As Integer)
    Select Case Index
        Case 0
            If Me.optCP(0) Then
                lvCPMode = "C"
            Else
                lvCPMode = "P"
            End If
        Case 1
            If Me.optCP(1) Then
                lvCPMode = "P"
            Else
                lvCPMode = "C"
            End If
    End Select
    Me.PPTR(1) = ""
    Me.PPTR(2) = ""
    UpdatePPTR "X", "*"
End Sub
Private Sub Raw_Click()
    UpdateCPDisplay
End Sub
Private Sub RemDisplay_Change()
    LoadFlexGrid
End Sub
