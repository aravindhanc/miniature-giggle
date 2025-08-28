VERSION 5.00
Begin VB.Form frmAgents 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Spacetrack Agents"
   ClientHeight    =   5715
   ClientLeft      =   1095
   ClientTop       =   330
   ClientWidth     =   8235
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmAgents.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5715
   ScaleWidth      =   8235
   Begin VB.TextBox txtComm 
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   4455
      Left            =   5760
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   45
      Top             =   960
      Width           =   2295
   End
   Begin VB.CommandButton cmdFind 
      Caption         =   "Find Agent"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   6000
      TabIndex        =   44
      Top             =   120
      Width           =   2055
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Created"
      Height          =   285
      Index           =   30
      Left            =   3960
      TabIndex        =   43
      Top             =   3360
      Width           =   1215
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "BillTo"
      Height          =   285
      Index           =   26
      Left            =   3960
      TabIndex        =   41
      Top             =   3000
      Width           =   1575
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "AgentStatus"
      Height          =   285
      Index           =   25
      Left            =   1440
      TabIndex        =   39
      Top             =   4575
      Width           =   1335
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "AgentPhone"
      Height          =   285
      Index           =   24
      Left            =   1440
      TabIndex        =   37
      Top             =   2760
      Width           =   1575
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "IATA"
      Height          =   285
      Index           =   23
      Left            =   1440
      TabIndex        =   35
      Top             =   5040
      Width           =   1335
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "CurrCode"
      Height          =   285
      Index           =   22
      Left            =   1440
      TabIndex        =   33
      Top             =   4800
      Width           =   1335
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "FaxNo"
      Height          =   285
      Index           =   21
      Left            =   1440
      TabIndex        =   31
      Top             =   3000
      Width           =   1575
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "AgenID"
      Height          =   285
      Index           =   20
      Left            =   3960
      TabIndex        =   29
      Top             =   2760
      Width           =   1575
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Type"
      Height          =   285
      Index           =   19
      Left            =   1440
      TabIndex        =   27
      Top             =   4335
      Width           =   1335
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "DMASMSA"
      Height          =   285
      Index           =   18
      Left            =   1440
      TabIndex        =   25
      Top             =   4080
      Width           =   1335
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Coverage"
      Height          =   285
      Index           =   17
      Left            =   1440
      TabIndex        =   23
      Top             =   3840
      Width           =   1335
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Geog"
      Height          =   285
      Index           =   16
      Left            =   1440
      TabIndex        =   21
      Top             =   3600
      Width           =   1335
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "RTLC"
      Height          =   285
      Index           =   15
      Left            =   1440
      TabIndex        =   19
      Top             =   3360
      Width           =   1335
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "PostalCountry"
      ForeColor       =   &H00004000&
      Height          =   285
      Index           =   14
      Left            =   3000
      TabIndex        =   17
      Top             =   2400
      Width           =   2535
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "PostalPCode"
      ForeColor       =   &H00004000&
      Height          =   285
      Index           =   13
      Left            =   1440
      TabIndex        =   16
      Top             =   2400
      Width           =   1575
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "PostalState"
      ForeColor       =   &H00004000&
      Height          =   285
      Index           =   12
      Left            =   3000
      TabIndex        =   15
      Top             =   2160
      Width           =   2535
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "PostalCity"
      ForeColor       =   &H00004000&
      Height          =   285
      Index           =   11
      Left            =   1440
      TabIndex        =   14
      Top             =   2160
      Width           =   1575
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "PostalAddr2"
      ForeColor       =   &H00004000&
      Height          =   285
      Index           =   10
      Left            =   1440
      TabIndex        =   13
      Top             =   1920
      Width           =   4095
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "PostalAddr1"
      ForeColor       =   &H00004000&
      Height          =   285
      Index           =   9
      Left            =   1440
      TabIndex        =   12
      Top             =   1680
      Width           =   4095
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Country"
      ForeColor       =   &H00400000&
      Height          =   285
      Index           =   8
      Left            =   3000
      TabIndex        =   10
      Top             =   1440
      Width           =   2535
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Pcode"
      ForeColor       =   &H00400000&
      Height          =   285
      Index           =   7
      Left            =   1440
      TabIndex        =   9
      Top             =   1440
      Width           =   1575
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "State"
      ForeColor       =   &H00400000&
      Height          =   285
      Index           =   6
      Left            =   3000
      TabIndex        =   8
      Top             =   1200
      Width           =   2535
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "City"
      ForeColor       =   &H00400000&
      Height          =   285
      Index           =   5
      Left            =   1440
      TabIndex        =   7
      Top             =   1200
      Width           =   1575
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Addr2"
      ForeColor       =   &H00400000&
      Height          =   285
      Index           =   4
      Left            =   1440
      TabIndex        =   6
      Top             =   960
      Width           =   4095
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Addr1"
      ForeColor       =   &H00400000&
      Height          =   285
      Index           =   3
      Left            =   1440
      TabIndex        =   5
      Top             =   720
      Width           =   4095
   End
   Begin VB.TextBox txtFields 
      BackColor       =   &H0000FFFF&
      DataField       =   "AgencyName"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Index           =   2
      Left            =   480
      TabIndex        =   3
      Top             =   360
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "AgencyActualName"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   435
      Index           =   1
      Left            =   960
      TabIndex        =   2
      Top             =   120
      Width           =   4935
   End
   Begin VB.TextBox txtFields 
      BackColor       =   &H0000FFFF&
      DataField       =   "AgenKey"
      Height          =   285
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   360
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Label lblLabels 
      Caption         =   "Commissions"
      Height          =   255
      Index           =   0
      Left            =   5760
      TabIndex        =   46
      Top             =   600
      Width           =   1575
   End
   Begin VB.Label lblLabels 
      Caption         =   "Created"
      Height          =   255
      Index           =   30
      Left            =   3120
      TabIndex        =   42
      Top             =   3360
      Width           =   855
   End
   Begin VB.Label lblLabels 
      Caption         =   "BillTo"
      Height          =   255
      Index           =   26
      Left            =   3120
      TabIndex        =   40
      Top             =   3000
      Width           =   615
   End
   Begin VB.Label lblLabels 
      Caption         =   "AgentStatus"
      Height          =   255
      Index           =   25
      Left            =   240
      TabIndex        =   38
      Top             =   4575
      Width           =   1095
   End
   Begin VB.Label lblLabels 
      Caption         =   "Phone"
      Height          =   255
      Index           =   24
      Left            =   240
      TabIndex        =   36
      Top             =   2760
      Width           =   855
   End
   Begin VB.Label lblLabels 
      Caption         =   "IATA"
      Height          =   255
      Index           =   23
      Left            =   240
      TabIndex        =   34
      Top             =   5040
      Width           =   615
   End
   Begin VB.Label lblLabels 
      Caption         =   "CurrCode"
      Height          =   255
      Index           =   22
      Left            =   240
      TabIndex        =   32
      Top             =   4815
      Width           =   855
   End
   Begin VB.Label lblLabels 
      Caption         =   "FaxNo"
      Height          =   255
      Index           =   21
      Left            =   240
      TabIndex        =   30
      Top             =   3000
      Width           =   735
   End
   Begin VB.Label lblLabels 
      Caption         =   "AgenID"
      Height          =   255
      Index           =   20
      Left            =   3120
      TabIndex        =   28
      Top             =   2760
      Width           =   855
   End
   Begin VB.Label lblLabels 
      Caption         =   "Type"
      Height          =   255
      Index           =   19
      Left            =   240
      TabIndex        =   26
      Top             =   4335
      Width           =   735
   End
   Begin VB.Label lblLabels 
      Caption         =   "DMASMSA"
      Height          =   255
      Index           =   18
      Left            =   240
      TabIndex        =   24
      Top             =   4080
      Width           =   975
   End
   Begin VB.Label lblLabels 
      Caption         =   "Coverage"
      Height          =   255
      Index           =   17
      Left            =   240
      TabIndex        =   22
      Top             =   3840
      Width           =   975
   End
   Begin VB.Label lblLabels 
      Caption         =   "Geog"
      Height          =   255
      Index           =   16
      Left            =   240
      TabIndex        =   20
      Top             =   3600
      Width           =   855
   End
   Begin VB.Label lblLabels 
      Caption         =   "RTLC"
      Height          =   255
      Index           =   15
      Left            =   240
      TabIndex        =   18
      Top             =   3360
      Width           =   975
   End
   Begin VB.Label lblLabels 
      Caption         =   "Postal"
      Height          =   255
      Index           =   9
      Left            =   240
      TabIndex        =   11
      Top             =   1680
      Width           =   735
   End
   Begin VB.Label lblLabels 
      Caption         =   "Address"
      Height          =   255
      Index           =   3
      Left            =   240
      TabIndex        =   4
      Top             =   840
      Width           =   1095
   End
   Begin VB.Label lblLabels 
      Caption         =   "Agency"
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   735
   End
End
Attribute VB_Name = "frmAgents"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim WithEvents agRS As ADODB.Recordset
Attribute agRS.VB_VarHelpID = -1

Private Sub cmdFind_Click()
    G_SearchAgentID = ""
    frmAgentSearch.Show vbModal
    If CalcLen(G_SearchAgentID) > 0 Then
        ShowAgent G_SearchAgentID
    End If
End Sub
Private Sub ShowAgent(agID As String)
    Dim x   As String
    Dim oText As TextBox
    
    On Error GoTo GB_ERR
    
    x = "select * from agents where AgenKey='" & agID & "'"
    Set agRS = New ADODB.Recordset
    agRS.Open x, gSTDB, adOpenStatic, adLockReadOnly
    
    For Each oText In Me.txtFields
        Set oText.DataSource = agRS
    Next
    LoadCommissions agID
GB_END:
    Exit Sub
GB_ERR:
    Ehandler Err.Number, Err.Description
    GoTo GB_END
End Sub
Private Sub LoadCommissions(agID As String)
    
    Dim rs      As ADODB.Recordset
    Dim rsSQL   As String
    Dim rsOpen  As Boolean
    Dim osp     As VB6MousePointer
    Dim i       As Integer
    Dim x       As String
    
    osp = GetMousePointer
    rsOpen = False
    Me.txtComm = ""
    On Error GoTo LC_ERR
    
    rsSQL = "select * from AgentsCommRates " & _
        "where CommRateAgenKey='" & agID & "' " & _
        "order by CommRateID"
    SetMousePointer vb6Hourglass
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gSTDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    i = 0
    x = ""
    With rs
        Do Until .EOF
            If i > 0 Then x = x & vbCrLf
            x = x & ![CommRateID] & " - "
                If ![CommRateType] = "P" Then
                    x = x & ![CommRateVal] & "%"
                Else
                    x = x & "$" & ![CommRateVal]
                End If
            i = i + 1
            .MoveNext
        Loop
    End With
    Me.txtComm = x
LC_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LC_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LC_END
End Sub
Private Sub Form_Load()
    Set agRS = New ADODB.Recordset
    ShowAgent 0
End Sub
Private Sub Form_Unload(Cancel As Integer)
    SetMousePointer vb6Default
End Sub
