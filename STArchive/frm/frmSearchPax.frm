VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmSearchPax 
   Caption         =   "Search for Bookings/Passengers"
   ClientHeight    =   4410
   ClientLeft      =   3525
   ClientTop       =   1845
   ClientWidth     =   8655
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmSearchPax.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   4410
   ScaleWidth      =   8655
   Begin VB.Frame Frame1 
      Height          =   1275
      Left            =   6720
      TabIndex        =   14
      Top             =   120
      Width           =   1860
      Begin VB.CommandButton CloseButton 
         Caption         =   "Close"
         Height          =   375
         Left            =   120
         TabIndex        =   6
         Top             =   840
         Width           =   1635
      End
      Begin VB.CommandButton ClearButton 
         Caption         =   "Clear Selections"
         Height          =   375
         Left            =   120
         TabIndex        =   5
         Top             =   480
         Width           =   1635
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "Search"
         Height          =   375
         Left            =   120
         TabIndex        =   4
         Top             =   120
         Width           =   1635
      End
   End
   Begin VB.Frame SearchFrame 
      Caption         =   "Search Criteria"
      Height          =   1275
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   6495
      Begin MSComCtl2.DTPicker DispDate 
         Height          =   300
         Left            =   3615
         TabIndex        =   15
         Top             =   480
         Width           =   2235
         _ExtentX        =   3942
         _ExtentY        =   529
         _Version        =   393216
         Format          =   59179009
         CurrentDate     =   36872
      End
      Begin VB.CommandButton cmdFindAgent 
         Caption         =   "..."
         Height          =   240
         Left            =   5880
         TabIndex        =   3
         ToolTipText     =   "Search for Agent"
         Top             =   840
         Width           =   435
      End
      Begin VB.TextBox LookAgent 
         Height          =   300
         Left            =   990
         Locked          =   -1  'True
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   840
         Width           =   4835
      End
      Begin VB.TextBox AgentID 
         BackColor       =   &H0000FFFF&
         Enabled         =   0   'False
         Height          =   300
         Left            =   1920
         Locked          =   -1  'True
         TabIndex        =   12
         Top             =   150
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.TextBox StartDepDate 
         BackColor       =   &H0000FFFF&
         Enabled         =   0   'False
         Height          =   300
         Left            =   1440
         Locked          =   -1  'True
         TabIndex        =   10
         Top             =   150
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.TextBox TourLike 
         Height          =   300
         Left            =   2400
         TabIndex        =   2
         Top             =   480
         Width           =   1095
      End
      Begin VB.TextBox LastName 
         Height          =   300
         Left            =   120
         TabIndex        =   1
         Top             =   510
         Width           =   2175
      End
      Begin VB.Label Label5 
         Caption         =   "Agency"
         Height          =   255
         Left            =   120
         TabIndex        =   11
         Top             =   870
         Width           =   705
      End
      Begin VB.Label Label4 
         Caption         =   "Departing on or After"
         Height          =   255
         Left            =   3600
         TabIndex        =   9
         Top             =   270
         Width           =   1575
      End
      Begin VB.Label Label2 
         Caption         =   "Tour Like"
         Height          =   255
         Left            =   2400
         TabIndex        =   8
         Top             =   270
         Width           =   855
      End
      Begin VB.Label Label1 
         Caption         =   "Last Name Like"
         Height          =   255
         Left            =   120
         TabIndex        =   7
         Top             =   270
         Width           =   1215
      End
   End
   Begin MSDataGridLib.DataGrid paxGrid 
      Align           =   2  'Align Bottom
      Height          =   2895
      Left            =   0
      TabIndex        =   16
      Top             =   1515
      Width           =   8655
      _ExtentX        =   15266
      _ExtentY        =   5106
      _Version        =   393216
      AllowUpdate     =   -1  'True
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   13
      RowDividerStyle =   0
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   6.75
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
Attribute VB_Name = "frmSearchPax"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim WithEvents datPaxData   As ADODB.Recordset
Attribute datPaxData.VB_VarHelpID = -1
Dim lcNumPax                As Long
Dim lvSearchSQL             As String
    
Private Sub ClearButton_Click()
    Me.LastName = ""
    Me.TourLike = ""
    Me.LookAgent = ""
    Me.AgentID = 0
    Me.SearchFrame.Refresh
End Sub
Private Sub CloseButton_Click()
    Unload Me
End Sub
Private Sub cmdFindAgent_Click()
    frmAgentSearch.Show vbModal
    Me.AgentID = G_SearchAgentID
    Me.LookAgent = GetAgency()
End Sub
Private Sub cmdSearch_Click()
    BuildSQLStmnt
    SearchForBookings
End Sub
Private Sub Form_Load()
    
    Dim tSQL        As String
    Dim i           As Integer
    
    On Error Resume Next
             
    If CalcLen(G_StartDepDate) > 0 Then
        Me.DispDate = Format(G_StartDepDate, "Short Date")
        Me.StartDepDate = G_StartDepDate
    Else
        Me.DispDate = Format(Date, "Short Date")
        Me.StartDepDate = Date
    End If
    
    Me.AgentID = 0
    Me.TourLike = G_TourLike
    Me.LastName = G_LastName
    SetColWidths
    SetMousePointer vb6Normal
    
End Sub
Private Sub BuildSQLStmnt()

    Dim paxSQL      As String
    Dim paxWhere    As String
    Dim tmpS        As String
    
    On Error Resume Next
    
    Me.StartDepDate = CDate(Me.DispDate)
    
    paxSQL = "SELECT [Titl] + ' ' + [FirstName] + ' ' + [LastName] AS PaxName, " & _
        "Bkng.Tour, Bkng.DDate, Passengers.BookNum, " & _
        "Passengers.PaxID, " & _
        "PaxDeleted = CASE [PaxStatus] WHEN 3 THEN 'DELETED' ELSE 'No' END " & _
        "FROM Passengers INNER JOIN Bkng ON " & _
        "Passengers.BookNum = Bkng.BookNum "
    paxWhere = ""
    If Len(Me.LastName) > 0 Then
        If Len(paxWhere) > 0 Then paxWhere = paxWhere & " And"
        paxWhere = paxWhere & _
                    " (Passengers.LastName Like '" & DbleApostrophe(Me.LastName) & "%')"
    End If
    If Len(Me.TourLike) > 0 Then
        If Len(paxWhere) > 0 Then paxWhere = paxWhere & " And"
        paxWhere = paxWhere & _
                " (Bkng.Tour like '" & FixQuote(Me.TourLike) & "%')"
    End If
    If intNullToZero(Me.AgentID) <> 0 Then
        If Len(paxWhere) > 0 Then paxWhere = paxWhere & " And"
        paxWhere = paxWhere & "(Bkng.Agency='" & Me.AgentID & "')"
    End If
    
    If Len(paxWhere) > 0 Then paxWhere = paxWhere & " And"
    paxWhere = paxWhere & "(Bkng.DDate>=" & ADODateString(CDate(Me.StartDepDate)) & ")"
    
    tmpS = paxSQL
    If Len(paxWhere) > 0 Then
        tmpS = tmpS & " Where (" & paxWhere & ")"
    End If
    
    lvSearchSQL = tmpS
    
End Sub
Private Sub SearchForBookings()
    
    SetMousePointer vb6Hourglass
    Set datPaxData = New ADODB.Recordset
    datPaxData.Open lvSearchSQL, gSTDB, adOpenKeyset, adLockReadOnly
    Set Me.paxGrid.DataSource = datPaxData
    SetColWidths
    
    If datPaxData.EOF Then
        lcNumPax = 0
    Else
        lcNumPax = datPaxData.RecordCount
    End If
    SetMousePointer vb6Normal
    
End Sub
Private Sub Form_Resize()
    If Me.height < 4275 Then Me.height = 4275
    If Me.width < 8775 Then Me.width = 8775
End Sub
Private Sub Form_Unload(Cancel As Integer)
    
    On Error Resume Next
    
    G_AgentID = Me.AgentID
    G_TourLike = Me.TourLike
    G_LastName = Me.LastName
    G_StartDepDate = Me.StartDepDate
    SetMousePointer vb6Normal
End Sub
Private Sub LastName_KeyPress(KeyAscii As Integer)
    If KeyAscii <> 0 And KeyAscii <> 13 Then
        KeyAscii = cv.UCaseAscii(KeyAscii)
    End If
End Sub
Private Sub paxGrid_ColResize(ByVal ColIndex As Integer, Cancel As Integer)
    Dim iDx     As Integer
    iDx = ColIndex
    If iDx < GC_PaxSearchCols Then
        GV_PaxSearchWidth(iDx) = Me.paxGrid.Columns(iDx).width
    End If
End Sub
Private Sub PaxGrid_DblClick()
    G_SearchBKNG = datPaxData![BookNum]
    G_SearchPAX = datPaxData![Paxid]
    Unload Me
End Sub
Private Sub SetColWidths()
    Dim i   As Integer
    Dim j   As Integer
    i = Me.paxGrid.Columns.count - 1
    If i < GC_PaxSearchCols Then
        For j = 0 To i
            Me.paxGrid.Columns(j).width = GV_PaxSearchWidth(j)
        Next j
    End If
    If i > 4 Then Me.paxGrid.Columns(5).NumberFormat = "Yes/No"
End Sub
Private Function GetAgency() As String

    Dim tSQL            As String
    Dim tSet            As ADODB.Recordset
    Dim tSetOpen        As Boolean
    
    tSetOpen = False
    GetAgency = ""
    On Error Resume Next
    
    tSQL = "SELECT [AgentPhone] + '  ' + " & _
            "[AgencyActualName] + ' ' + [Addr1] + ' ' + " & _
            "[Pcode] AS AgentAddrString FROM Agents " & _
            "Where Agents.AgenKey='" & _
            intNullToZero(Me.AgentID) & "'"
    
    Set tSet = New ADODB.Recordset
    tSet.Open tSQL, gSTDB, adOpenKeyset, adLockReadOnly
    tSetOpen = True
    With tSet
        If Not .EOF Then
            .MoveFirst
            GetAgency = NullToS(![AgentAddrString])
        End If
    End With
    
    If tSetOpen Then
        tSetOpen = False
        tSet.Close
    End If
    Set tSet = Nothing
End Function
Private Sub TourLike_KeyPress(KeyAscii As Integer)
    If KeyAscii <> 0 And KeyAscii <> 13 Then
        KeyAscii = cv.UCaseAscii(KeyAscii)
    End If
End Sub
