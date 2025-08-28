VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmAgentSearch 
   Caption         =   "Find Travel Agent"
   ClientHeight    =   4290
   ClientLeft      =   2010
   ClientTop       =   1425
   ClientWidth     =   8730
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmAgentSearch.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   4290
   ScaleWidth      =   8730
   Begin VB.Frame frameSearchPars 
      Caption         =   "Search Parameters:"
      Height          =   1335
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   8655
      Begin VB.ComboBox LookForType 
         Height          =   315
         Left            =   5760
         TabIndex        =   12
         Top             =   840
         Width           =   1695
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "Clear"
         Height          =   285
         Left            =   5760
         TabIndex        =   11
         ToolTipText     =   "Clear search fields"
         Top             =   240
         Width           =   1095
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "Search"
         Height          =   285
         Left            =   7320
         TabIndex        =   4
         Top             =   240
         Width           =   1095
      End
      Begin VB.TextBox LookForPCode 
         Height          =   315
         Left            =   4320
         TabIndex        =   3
         Top             =   840
         Width           =   1455
      End
      Begin VB.TextBox LookForPhone 
         Height          =   315
         Left            =   2640
         TabIndex        =   2
         Top             =   840
         Width           =   1695
      End
      Begin VB.TextBox LookForShortName 
         Height          =   315
         Left            =   240
         TabIndex        =   1
         Top             =   840
         Width           =   2415
      End
      Begin VB.Label Label6 
         Caption         =   "Type"
         Height          =   255
         Index           =   1
         Left            =   5760
         TabIndex        =   13
         Top             =   600
         Width           =   1455
      End
      Begin VB.Label Label7 
         Caption         =   "(Double click on Grid to Select Agency)"
         Height          =   255
         Left            =   360
         TabIndex        =   14
         Top             =   240
         Width           =   3135
      End
      Begin VB.Label Label6 
         Caption         =   "Postal Code"
         Height          =   255
         Index           =   0
         Left            =   4320
         TabIndex        =   10
         Top             =   600
         Width           =   1455
      End
      Begin VB.Label Label5 
         Caption         =   "Type"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2400
         TabIndex        =   9
         Top             =   960
         Width           =   615
      End
      Begin VB.Label Label4 
         Caption         =   "Category"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   240
         TabIndex        =   8
         Top             =   960
         Width           =   735
      End
      Begin VB.Label Label3 
         Caption         =   "Country"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   4080
         TabIndex        =   7
         Top             =   960
         Width           =   735
      End
      Begin VB.Label Label2 
         Caption         =   "Phone Like"
         Height          =   255
         Left            =   2640
         TabIndex        =   6
         Top             =   600
         Width           =   1215
      End
      Begin VB.Label Label1 
         Caption         =   "Name Like"
         Height          =   255
         Left            =   240
         TabIndex        =   5
         Top             =   600
         Width           =   1215
      End
   End
   Begin MSDataGridLib.DataGrid gridAgents 
      Height          =   2775
      Left            =   0
      TabIndex        =   15
      Top             =   1440
      Width           =   7800
      _ExtentX        =   13758
      _ExtentY        =   4895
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
Attribute VB_Name = "frmAgentSearch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim lvNumAgents             As Long
Dim WithEvents datAgents    As ADODB.Recordset
Attribute datAgents.VB_VarHelpID = -1
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long
 
Private Sub cmdClear_Click()
    Me.LookForPCode = ""
    Me.LookForPhone = ""
    Me.LookForShortName = ""
    Me.LookForType = ""
End Sub
Private Sub cmdSearch_Click()
    SetAgentsRecSource
End Sub
Private Sub Form_Load()
    lvNumAgents = 0
    G_SearchAgentID = ""
    With Me.LookForType
        .clear
        .AddItem "1=Normal"
        .AddItem "2=Direct"
        .ListIndex = 0
    End With
    
    Call InitForm(Me)
    
End Sub
Private Sub SetAgentsRecSource()

    Dim tmpS        As String
    
    On Error GoTo GB_ERR
    
    lvNumAgents = 0
    SetMousePointer vb6Hourglass
    tmpS = BuildSQLStmnt
    Set datAgents = New ADODB.Recordset
    datAgents.Open tmpS, gSTDB, adOpenKeyset, adLockReadOnly
    Set Me.gridAgents.DataSource = datAgents
    Me.gridAgents.Refresh
    lvNumAgents = datAgents.RecordCount
    SetMousePointer vb6Normal
GB_END:
    Exit Sub
GB_ERR:
    Ehandler Err.Number, Err.Description
    GoTo GB_END
End Sub
Private Function BuildSQLStmnt() As String

    Const hSQLv2 = "SELECT Agents.AgencyActualName, " & _
                "Agents.AgentPhone, " & _
                "Agents.Addr1 AS Address, " & _
                "Agents.Pcode AS Postal, " & _
                "Agents.Country, " & _
                "Agents.Type AS AType, " & _
                "Agents.RTLC As RetailChain, " & _
                "Agents.AgenKey " & _
                "FROM Agents "
    Const oSQLv2 = "ORDER BY " & _
                "Agents.AgencyActualName, " & _
                "Agents.Pcode"

    Dim wSQL            As String
    Dim tmpS            As String
    
    wSQL = ""
    tmpS = ""
    
    On Error Resume Next
    
    If CalcLen(Me.LookForShortName) > 0 Then
        If Len(wSQL) < 1 Then
            wSQL = "Where ("
        Else
            wSQL = wSQL & " And "
        End If
        wSQL = wSQL & "((Agents.AgencyActualName) Like '" & _
                    FixQuote(Me.LookForShortName) & "%')"
    End If
    If CalcLen(Me.LookForPhone) > 0 Then
        If Len(wSQL) < 1 Then
            wSQL = "Where ("
        Else
            wSQL = wSQL & " And "
        End If
            wSQL = wSQL & "((Agents.AgentPhone) Like '" & _
                    FixQuote(Me.LookForPhone) & "%')"
    End If
    If CalcLen(Me.LookForPCode) > 0 Then
        If Len(wSQL) < 1 Then
            wSQL = "Where ("
        Else
            wSQL = wSQL & " And "
        End If
        wSQL = wSQL & "((Agents.PCode) = '" & _
                Me.LookForPCode & "')"
    End If
    If Me.LookForType.ListIndex > -1 Then
        If Len(wSQL) < 1 Then
            wSQL = "Where ("
        Else
            wSQL = wSQL & " And "
        End If
            wSQL = wSQL & "((Agents.Type) = " & _
                    Me.LookForType.ListIndex + 1 & ")"
    End If
    If Len(wSQL) > 0 Then wSQL = wSQL & ") "
   
    tmpS = hSQLv2 & wSQL & oSQLv2
    BuildSQLStmnt = tmpS
    
End Function
Private Sub Form_Resize()
    On Error Resume Next
    
    Call ResizeMe(Me)
    
'    If Me.height < 5445 Then Me.height = 5445
'    If Me.width < 9000 Then Me.width = 9000
'    With Me.gridAgents
'        .Left = Me.ScaleLeft
'        .width = Me.ScaleWidth
'        .Top = Me.frameSearchPars.Top + Me.frameSearchPars.height + 50
'        .height = Me.height - (.Top + 300)
'    End With
End Sub
Private Sub gridAgents_ColResize(ByVal ColIndex As Integer, Cancel As Integer)
    Dim i   As Integer
    i = Me.gridAgents.Columns(ColIndex).width
    If ColIndex < GC_AgentSearchCols Then
        GV_AgentSearchDispWidth(ColIndex) = i
    End If
End Sub
Private Sub gridAgents_DblClick()
    On Error Resume Next
    G_SearchAgentID = datAgents![AgenKey]
    SetAgencyGlobalObject G_SearchAgentID
    Unload Me
End Sub
Private Sub LookForShortName_KeyPress(KeyAscii As Integer)
    If KeyAscii <> 8 And KeyAscii <> 13 Then
        KeyAscii = cv.UCaseAscii(KeyAscii)
    End If
End Sub
