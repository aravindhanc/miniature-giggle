VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmState 
   Caption         =   "States"
   ClientHeight    =   4680
   ClientLeft      =   165
   ClientTop       =   735
   ClientWidth     =   5445
   Icon            =   "frmState.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   4680
   ScaleWidth      =   5445
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox cmbCnty 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   240
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   480
      Width           =   3735
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Modify ..."
      Height          =   375
      Index           =   2
      Left            =   3960
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   4200
      Width           =   855
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Delete"
      Height          =   375
      Index           =   1
      Left            =   2280
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   4200
      Width           =   855
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Add ..."
      Height          =   375
      Index           =   0
      Left            =   840
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   4200
      Width           =   855
   End
   Begin VB.CommandButton btnClose 
      Caption         =   "&Close"
      Height          =   375
      Left            =   4200
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   480
      Width           =   1095
   End
   Begin MSFlexGridLib.MSFlexGrid grdDict 
      Height          =   2775
      Left            =   240
      TabIndex        =   4
      Top             =   1320
      Width           =   5055
      _ExtentX        =   8916
      _ExtentY        =   4895
      _Version        =   393216
      AllowUserResizing=   3
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&List of Countries:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   7
      Top             =   240
      Width           =   1935
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&States:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   6
      Top             =   1080
      Width           =   3135
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   5760
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   0
      X2              =   5760
      Y1              =   12
      Y2              =   12
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Print"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu edtmnu 
         Caption         =   "&Add"
         Index           =   0
      End
      Begin VB.Menu edtmnu 
         Caption         =   "&Delete"
         Index           =   1
      End
      Begin VB.Menu edtmnu 
         Caption         =   "&Modify"
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmState"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean
Dim clp$

Private Sub btnClose_Click()
    Call flemnu_Click(2)
End Sub
Private Sub btnsel_Click(Index As Integer)
    Call edtmnu_Click(Index)
End Sub
Private Sub cmbCnty_Click()
Dim i As Integer
Dim j As Integer
Dim maxID&
Dim rcds&
Dim txtSQL$
    
    'clear grid
    grdDict.clear
    grdDict.row = 0
    grdDict.rowsel = grdDict.Rows - 1
    grdDict.col = 0
    grdDict.ColSel = grdDict.Cols - 1

    grdDict.clip = clp$

    txtSQL$ = "select state_id, state_name, timezone from state where country_id = " & cmbCnty.ItemData(cmbCnty.ListIndex) & " order by state_name"
    'execute, then check if records exist
    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
    If rcds& > 0 Then
        RECSET(0).MoveFirst
        
        'resize grid rows
        If rcds& > grdDict.Rows - 1 Then  'accnt for titles
            grdDict.Rows = rcds& + 1
        End If
        
        'load grid, the first value is an ID and entered into the grid array
        i = 0
        Do Until RECSET(0).EOF
            'enter value into correct row
            i = i + 1
            grdDict.row = i
            For j = 0 To 2
                grdDict.col = j
                If Not vb6IsNull(RECSET(0).Fields(j).Value) Then
                    grdDict.Text = RECSET(0).Fields(j).Value
                End If
            Next j
            RECSET(0).MoveNext
        Loop
    End If

    'display first row
    grdDict.TopRow = 1

    'make first data cell the active cell
    grdDict.row = 1
    grdDict.col = 1

    Exit Sub

End Sub
Private Sub edtmnu_Click(Index As Integer)
Dim i As Integer
Dim txtSQL$
    
    Select Case Index
    Case 0:   'add row
        gMODIFY = False
        LoadVBForm frmAddState
        frmAddState.Caption = "Add " & frmAddState.Caption

        txtSQL$ = "select max(state_id) from state"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            
            frmAddState!txtItem(3).Text = Trim(cmbCnty.List(cmbCnty.ListIndex))
            If Not vb6IsNull(RECSET(0).Fields(0).Value) Then
                frmAddState!txtItem(0).Text = Trim$(Str(RECSET(0).Fields(0).Value + 1))
            Else
                frmAddState!txtItem(0).Text = "1"
            End If
        End If
        frmAddState!txtItem(2).Text = cmbCnty.ItemData(cmbCnty.ListIndex)
        
        gCHANGE = False
        frmAddState.Show vbModal  'modal
        If gCHANGE Then Call cmbCnty_Click

    Case 1:   'delete row
        grdDict.row = grdDict.rowsel
        grdDict.col = 0
        If Len(Trim$(grdDict.Text)) < 1 Then Exit Sub
        
        If MsgBox("It is highly recommended that you Do Not delete this State. Are you absolutely sure you want to continue with the Deletion ?", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If
        
        'delete data
        txtSQL$ = "delete from state where state_id = " & grdDict.Text
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then Exit Sub

        For i = 0 To 1
            grdDict.col = i
            grdDict.Text = ""
        Next i
        
    Case 2:   'gMODIFY row
        grdDict.row = grdDict.rowsel
        grdDict.col = 1
        If Len(Trim$(grdDict.Text)) < 1 Then Exit Sub
        
        gMODIFY = True
        LoadVBForm frmAddState
        frmAddState.Caption = "Modify " & frmAddState.Caption
        
        For i = 0 To 1
            grdDict.col = i
            frmAddState.txtItem(i).Text = grdDict.Text
        Next i
        frmAddState!txtItem(3).Text = cmbCnty.List(cmbCnty.ListIndex)
        
        For i = 0 To frmAddState.cmbTimeZone.ListCount - 1
            If frmAddState.cmbTimeZone.List(i) = grdDict.TextMatrix(grdDict.row, 2) Then
                frmAddState.cmbTimeZone.ListIndex = i
            End If
        Next
        frmAddState!lbl(0).enabled = False
        frmAddState!txtItem(0).enabled = False
        frmAddState.Show vbModal  'modal
        
        Call cmbCnty_Click
        
    
    End Select

End Sub

Private Sub flemnu_Click(Index As Integer)
Dim frmTxt$
Dim frmGrpTxt$
Dim rptName As String
Dim rptTitle As String
Dim sort() As String
Dim param() As String
Dim subfrmTxt() As String

Select Case Index

    Case 0: 'print
    
        ReDim param(0)
        ReDim sort(0)
        ReDim subfrmTxt(0)
        frmTxt = ""
        frmGrpTxt = ""
        rptName = gRPTDIR & "state.rpt"
        rptTitle = "List of States"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    Case 2: 'unload me
        Unload Me
End Select

End Sub

Private Sub Form_Activate()
    On Error Resume Next
    
    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If
    Me.edtmnu(0).enabled = prvModify
    Me.edtmnu(1).enabled = prvDelete
    Me.edtmnu(2).enabled = prvModify
    Me.btnSel(0).enabled = prvModify
    Me.btnSel(1).enabled = prvDelete
    Me.btnSel(2).enabled = prvModify
End Sub
Private Sub Form_Load()
Dim i As Integer
Dim txtSQL$

    'initialize grid
    grdDict.Cols = 3
    grdDict.row = 0
    
    'first column
    grdDict.ColWidth(0) = 500
    grdDict.col = 0
    grdDict.Text = "Id"
    
    'second column
    grdDict.ColWidth(1) = 2000
    grdDict.col = 1
    grdDict.Text = "Description"
    
    'third column
    grdDict.ColWidth(2) = 6500
    grdDict.col = 2
    grdDict.Text = "Time Zone"

    clp$ = "Id" & vbTab & "Description" & vbTab & "Time Zone"
    
    txtSQL$ = "select country_id, country_name from country order by country_name"
    Call LoadBox(cmbCnty, txtSQL$, 0)
    
End Sub
Private Sub grdDict_DblClick()
    If prvModify Then Call edtmnu_Click(2)
End Sub


