VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmLookup 
   BackColor       =   &H80000004&
   Caption         =   "Lookup Values"
   ClientHeight    =   8865
   ClientLeft      =   1740
   ClientTop       =   1785
   ClientWidth     =   6705
   ForeColor       =   &H80000008&
   Icon            =   "FRMLOOK.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   8865
   ScaleWidth      =   6705
   Begin VB.CommandButton cmdList 
      Caption         =   "List Alphabetically"
      Height          =   375
      Left            =   4800
      TabIndex        =   11
      Top             =   1080
      Width           =   1815
   End
   Begin VB.Frame Frame1 
      Height          =   975
      Left            =   120
      TabIndex        =   7
      Top             =   0
      Width           =   6495
      Begin VB.ComboBox cmbLook 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   120
         Style           =   2  'Dropdown List
         TabIndex        =   9
         Top             =   360
         Width           =   4935
      End
      Begin VB.CommandButton btnAdm 
         Caption         =   "Close"
         Height          =   375
         Left            =   5280
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   360
         Width           =   1095
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         Caption         =   "Lookup &Categories:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   10
         Top             =   120
         Width           =   1935
      End
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Add ..."
      Height          =   375
      Index           =   0
      Left            =   1095
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   6840
      Width           =   975
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Delete"
      Enabled         =   0   'False
      Height          =   375
      Index           =   1
      Left            =   2760
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   6840
      Width           =   975
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Modify ..."
      Height          =   375
      Index           =   2
      Left            =   4560
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   6840
      Width           =   975
   End
   Begin MSFlexGridLib.MSFlexGrid grdDict 
      Height          =   5055
      Left            =   120
      TabIndex        =   1
      Top             =   1560
      Width           =   6495
      _ExtentX        =   11456
      _ExtentY        =   8916
      _Version        =   393216
   End
   Begin VB.Label Label2 
      BackColor       =   &H00FFFFFF&
      Caption         =   $"FRMLOOK.frx":030A
      ForeColor       =   &H00000080&
      Height          =   765
      Left            =   120
      TabIndex        =   6
      Top             =   7920
      Width           =   6135
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "IMPORTANT NOTE : Never Modify/Delete lookup categories unless absolutely certain. Blank categories may be valid."
      ForeColor       =   &H00000080&
      Height          =   525
      Left            =   120
      TabIndex        =   5
      Top             =   7320
      Width           =   6135
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      Caption         =   "&Lookup Details:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   0
      Top             =   1200
      Width           =   1455
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Print Current Category"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Print All Categories"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   3
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu edtmnu 
         Caption         =   "&Add ..."
         Index           =   0
      End
      Begin VB.Menu edtmnu 
         Caption         =   "&Delete"
         Enabled         =   0   'False
         Index           =   1
      End
      Begin VB.Menu edtmnu 
         Caption         =   "&Modify ..."
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmLookup"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' APP-3167 KT 27102015 - Add new field in Lookup form and table to cater for Data Migration
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean
Dim clp$
Dim ListOrder           As Boolean


Private Sub btnAdm_Click()
    Unload Me
End Sub
Private Sub btnsel_Click(Index As Integer)
    Call edtmnu_Click(Index)
End Sub

Private Sub cmbLook_Click()
Dim i As Integer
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
    
    txtSQL$ = "select id, description, " & _
        "no_modify_sw from lookup " & _
        "where id > 0 and type = '" & _
        cmbLook.List(cmbLook.ListIndex)

    If ListOrder Then
        txtSQL$ = txtSQL$ & "' ORDER BY description"
    Else
        txtSQL$ = txtSQL$ & "' ORDER BY id"
    End If
    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
    If rcds& > 0 Then
        RECSET(0).MoveFirst
        
        'find max id value
        maxID& = 0
        Do Until RECSET(0).EOF
            If RECSET(0).fields(0).Value > maxID& Then
                maxID& = RECSET(0).fields(0).Value
            End If
            RECSET(0).MoveNext
        Loop
        RECSET(0).MoveFirst
        
        'resize grid rows
        If maxID& > grdDict.Rows - 1 Then  'accnt for titles
            grdDict.Rows = maxID& + 1
        End If
        
        'set row numbers
'        For i = 1 To grdDict.Rows - 1
'            'grdDict.col = 0
'            'grdDict.row = i
'            grdDict.TextMatrix(i, 0) = Format(i) & "."
'            If Not vb6IsNull(RECSET(0).Fields(1).Value) Then
'                grdDict.TextMatrix(i, 1) = RECSET(0).Fields(1).Value
'                grdDict.CellAlignment = flexAlignLeftCenter
'            End If
'        Next i
        
        'load grid, the first value is an ID and entered into the grid array
        i = 0
        Do Until RECSET(0).EOF
            'enter value into correct row
            i = i + 1
            grdDict.row = RECSET(0).fields(0).Value
            grdDict.TextMatrix(i, 0) = Format(RECSET(0).fields(0).Value) & "."
            grdDict.col = 1
            If Not vb6IsNull(RECSET(0).fields(1).Value) Then
                grdDict.TextMatrix(i, 1) = RECSET(0).fields(1).Value
                grdDict.CellAlignment = flexAlignLeftCenter
            End If
            
            RECSET(0).MoveNext
        Loop
    End If

    'display first row
    grdDict.TopRow = 1

    'make first data cell the active cell
    grdDict.row = 1
    grdDict.col = 1
    'Exit Sub
    
End Sub

Private Sub cmdList_Click()

    If ListOrder = True Then
        ListOrder = False
        cmdList.Caption = "List Alphabetically"
    Else
        ListOrder = True
        cmdList.Caption = "List Numerically "
    End If
    Call cmbLook_Click
    
End Sub

Private Sub edtmnu_Click(Index As Integer)
Dim i   As Integer
Dim x   As String
Dim txtSQL$

    x = UCase$(cmbLook.List(cmbLook.ListIndex))
    If x = "BRAND TYPE" _
        Or x = "PACKAGE TYPE" _
        Or x = "TOUR MARKET TYPE" _
        Or x = "TOUR CLASSIFICATION TYPE" Then
        If Not secUsrAdmin Then
            Call MsgBox("Access Denied." & _
                vbCrLf & vbCrLf & _
                "Items in this category can only be inserted, deleted or modified by " & _
                "the system administrator.", vbCritical + vbOKOnly, GetAppTitle)
            Exit Sub
        End If
    End If

    Select Case Index
    Case 0:   'add row
        
        gMODIFY = False
        LoadVBForm frmAddLook
        frmAddLook.Caption = "Add " & frmAddLook.Caption
        frmAddLook.Tag = UCase$(cmbLook.List(cmbLook.ListIndex))
        txtSQL$ = "select max(id) from lookup where type = '" & cmbLook.List(cmbLook.ListIndex) & "'"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            If Not vb6IsNull(RECSET(0).fields(0).Value) Then
                frmAddLook.txtItem(0).Text = Trim$(Str(RECSET(0).fields(0).Value + 1))
            Else
                frmAddLook.txtItem(0).Text = "1"
            End If
        End If
        frmAddLook.txtCurrentCategory = Me.cmbLook.ListIndex
        gCHANGE = False
        frmAddLook.Show vbModal  'modal
        If gCHANGE Then Call cmbLook_Click

    Case 1:   'delete row - disabled this feature
        
        If 1 = 1 Then Exit Sub

        grdDict.row = grdDict.rowsel
        grdDict.col = 1
        If Len(Trim$(grdDict.Text)) < 1 Then Exit Sub
        
        grdDict.col = 0
        txtSQL$ = "Select no_modify_sw from lookup where id = " & grdDict.Text & " and type = '" & cmbLook.List(cmbLook.ListIndex) & "'"
        If ATTEMPT(0, QUERY, txtSQL$, True) >= 0 Then
            If RECSET(0).fields(0).Value = 1 Then
                MsgBox ("This Item Cannot Be Modified.")
                Exit Sub
            End If
        End If
        
        If MsgBox("It is highly recommended that you Do Not delete this item. Are you absolutely sure you want to continue with the Deletion ?", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If
        
        'delete data
        grdDict.col = 0
        txtSQL$ = "delete from lookup where id = " & grdDict.Text & " and type = '" & cmbLook.List(cmbLook.ListIndex) & "' and no_modify_sw = 0"
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then Exit Sub

        grdDict.col = 1
        grdDict.Text = ""
        
    Case 2:   'gMODIFY row
        grdDict.row = grdDict.rowsel
        grdDict.col = 1
        If Len(Trim$(grdDict.Text)) < 1 Then Exit Sub
        
        grdDict.col = 0
        txtSQL$ = "Select no_modify_sw, DataMigration from lookup where id = " & grdDict.Text & " and type = '" & cmbLook.List(cmbLook.ListIndex) & "'"
        If ATTEMPT(0, QUERY, txtSQL$, True) >= 0 Then
            If RECSET(0).fields(0).Value = 1 Then
                MsgBox ("This Item Cannot Be Modified.")
                Exit Sub
            End If
        End If
        
        gMODIFY = True
        LoadVBForm frmAddLook
        frmAddLook.Caption = "Modify " & frmAddLook.Caption
        frmAddLook.Tag = UCase$(cmbLook.List(cmbLook.ListIndex))
        frmAddLook.txtItem(0).Text = Val(grdDict.Text)
        frmAddLook.txtMiscSubCat.Text = RECSET(0).fields(1)
        frmAddLook.txtCurrentCategory = Me.cmbLook.ListIndex
        For i = 0 To 1
            grdDict.col = i
            frmAddLook.txtItem(i).Text = grdDict.Text
        Next i
        
        frmAddLook!lbl(0).enabled = False
        frmAddLook!txtItem(0).enabled = False
        frmAddLook.Show vbModal  'modal
        
    End Select

End Sub
Private Sub flemnu_Click(Index As Integer)
Dim s As String
Dim frmTxt$
Dim frmGrpTxt$
Dim sort() As String
Dim subfrmTxt() As String
Dim param() As String
Dim rptTitle As String
Dim rptName As String
    
frmTxt$ = ""
frmGrpTxt = ""
ReDim sort(0)
ReDim subfrmTxt(0)
ReDim param(0)

    Select Case Index
    Case 0: 'print current category
        frmTxt = "{lookup.type} =  '" & Trim$(cmbLook.Text) & "'"
        rptTitle = "Lookup"
        rptName = gRPTDIR & "lookup.rpt"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
        
    Case 1: 'print All Categories
        frmTxt = "{lookup.id} >  0"
        rptTitle = "All Lookup Categories"
        rptName = gRPTDIR & "lookup_all.rpt"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    Case 3:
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
    Me.btnsel(0).enabled = prvModify
    Me.btnsel(1).enabled = prvDelete
    Me.btnsel(2).enabled = prvModify
End Sub
Private Sub Form_Load()
Dim i As Integer
Dim txtSQL$

    'initialize grid
    grdDict.Cols = 2
    grdDict.row = 0
    'first column
    grdDict.ColWidth(0) = 500
    grdDict.col = 0
    grdDict.Text = "Id"
    'second column
    grdDict.ColWidth(1) = 4800
    grdDict.col = 1
    grdDict.Text = "Description"

    clp$ = "Id" & vbTab & "Description"
    txtSQL$ = "select id, type from lookup where id = 0 order by type"
    Call LoadBox(cmbLook, txtSQL$, 0)
    Me.btnsel(1).enabled = False
    ListOrder = False

    
End Sub
Private Sub grdDict_DblClick()
    If prvModify Then Call edtmnu_Click(2)
End Sub

