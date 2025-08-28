VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmSupDetail 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Supplier Amenities"
   ClientHeight    =   4950
   ClientLeft      =   1725
   ClientTop       =   1770
   ClientWidth     =   5445
   ForeColor       =   &H80000008&
   Icon            =   "FRMSUPDETAIL.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   4950
   ScaleWidth      =   5445
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton btnAdm 
      Caption         =   "Close"
      Height          =   375
      Left            =   4200
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   360
      Width           =   1095
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Add ..."
      Height          =   375
      Index           =   4
      Left            =   840
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   4440
      Width           =   975
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Delete"
      Height          =   375
      Index           =   5
      Left            =   2520
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   4440
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Modify ..."
      Height          =   375
      Index           =   6
      Left            =   4320
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   4440
      Visible         =   0   'False
      Width           =   975
   End
   Begin MSFlexGridLib.MSFlexGrid grdDict 
      Height          =   3255
      Left            =   240
      TabIndex        =   3
      Top             =   1080
      Width           =   5055
      _ExtentX        =   8916
      _ExtentY        =   5741
      _Version        =   393216
   End
   Begin VB.ComboBox cmbLook 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   240
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   360
      Width           =   3735
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&Supplier Amenities:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   2
      Top             =   840
      Width           =   3135
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "Amenity &Categories:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   1935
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
      Begin VB.Menu optmnu 
         Caption         =   "Add A&menity Category..."
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "De&lete Amenity Category"
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "Modify Amenity &Category..."
         Index           =   2
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Add Amenity..."
         Index           =   4
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Delete Amenity "
         Index           =   5
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Modify Amenity..."
         Index           =   6
      End
   End
End
Attribute VB_Name = "frmSupDetail"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim clp$
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean

Private Sub btnAdm_Click()
    Unload Me
End Sub
Private Sub btnsel_Click(Index As Integer)
    Call optmnu_Click(Index)
End Sub

Private Sub cmbLook_Click()
Dim i As Integer
Dim maxID&
Dim rcds&
Dim txtSQL$
    
     'clear grid
    grdDict.clear
    grdDict.Row = 0
    grdDict.col = 0
    grdDict.ColSel = grdDict.Cols - 1
    grdDict.clip = clp$
    
    txtSQL$ = "select id, description, image_name FROM supplier_detail where supplier_id = 0 AND id > 0 and type = '" & cmbLook.List(cmbLook.ListIndex) & "' order by id"
    'execute, then check if records exist
    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
    If rcds& > 0 Then
        RECSET(0).MoveFirst
        
        'find max id value
        maxID& = 0
        Do Until RECSET(0).EOF
            If RECSET(0).Fields(0).Value > maxID& Then
                maxID& = RECSET(0).Fields(0).Value
            End If
            RECSET(0).MoveNext
        Loop
        RECSET(0).MoveFirst
        
        'resize grid rows
        If maxID& > grdDict.Rows - 1 Then  'accnt for titles
            grdDict.Rows = maxID& + 1
        End If
        
        'set row numbers
        For i = 1 To grdDict.Rows - 1
            grdDict.col = 0
            grdDict.Row = i
            grdDict.Text = Format(i) & "."
        Next i
        
        'load grid, the first value is an ID and entered into the grid array
        Do Until RECSET(0).EOF
            For i = 1 To RECSET(0).Fields.count - 1
                If Not vb6IsNull(RECSET(0).Fields(i).Value) Then
                    grdDict.TextMatrix(RECSET(0).Fields(0).Value, i) = RECSET(0).Fields(i).Value
            End If
            Next i
            RECSET(0).MoveNext
        Loop
    End If

    'display first row
    grdDict.TopRow = 1

    'make first data cell the active cell
    grdDict.Row = 1
    grdDict.col = 1

    Exit Sub

End Sub

Private Sub flemnu_Click(Index As Integer)
Dim s As String
Dim frmTxt$
Dim frmGrpTxt$
Dim rptName As String
Dim rptTitle As String
Dim sort() As String
Dim subfrmTxt() As String
Dim param() As String

    Select Case Index
    Case 0: 'print
        frmGrpTxt$ = ""
        ReDim param(0)
        ReDim sort(0)
        ReDim subfrmTxt(0)
        frmTxt$ = ""
        rptName = gRPTDIR & "supplier_detail.rpt"
        rptTitle = "Amenities"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    Case 2:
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
    
    Me.btnsel(4).enabled = prvModify
    Me.btnsel(5).enabled = prvDelete
    Me.btnsel(6).enabled = prvModify
    Me.optmnu(0).enabled = prvModify
    Me.optmnu(1).enabled = prvDelete
    Me.optmnu(2).enabled = prvModify
    Me.optmnu(4).enabled = prvModify
    Me.optmnu(5).enabled = prvDelete
    Me.optmnu(6).enabled = prvModify

End Sub

Private Sub Form_Load()
Dim i As Integer
Dim txtSQL$

    'initialize grid
    grdDict.Cols = 4
    grdDict.Row = 0
    grdDict.ColAlignment(0) = flexAlignRightCenter
    grdDict.ColAlignment(1) = flexAlignLeftCenter
    grdDict.ColAlignment(2) = flexAlignLeftCenter
    grdDict.ColAlignment(3) = flexAlignLeftCenter
    
    'first column
    grdDict.ColWidth(0) = 500
    grdDict.TextMatrix(0, 0) = "Id"
    
    'second column
    grdDict.ColWidth(1) = 2800
    grdDict.TextMatrix(0, 1) = "Description"

    grdDict.ColWidth(2) = 2800
    grdDict.TextMatrix(0, 2) = "Image"
    
    clp$ = "Id" & vbTab & "Description" & vbTab & "Image"
    
    txtSQL$ = "SELECT id, type FROM supplier_detail WHERE supplier_id = 0 AND id = 0 ORDER BY type"
    Call LoadBox(cmbLook, txtSQL$, 0)
    
End Sub
Private Sub grdDict_DblClick()
    If prvModify Then Call optmnu_Click(6)
End Sub
Private Sub optmnu_Click(Index As Integer)
Dim i As Integer
Dim txtSQL$, inCat$
Dim m   As VbMsgBoxResult
Dim cib As New clsInputBox

    Select Case Index
    Case 0:     'Add Category
        With cib
            .BoxCaption = "Add Amenity Category"
            .BoxPromptText = "Enter a Category Code:"
            .BoxDataType = ibxText
            .ShowDataTypeDescription = False
            .InputBoxValue "", inCat$, m
        End With
        If m = vbCancel Then Exit Sub
        If Len(Trim$(inCat)) > 0 Then
            inCat = UCase$(Trim$(inCat))
            txtSQL$ = "INSERT INTO supplier_detail (supplier_id, type, id) VALUES (0, '" & FixQuote(inCat) & "', 0)"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then Exit Sub
            
            cmbLook.AddItem inCat
            cmbLook.ListIndex = cmbLook.NewIndex
        End If
        
    Case 1:     'Delete Category
        If cmbLook.ListIndex < 0 Then Exit Sub
        If MsgBox("It is highly recommended that you Do Not delete this item. Are you absolutely sure you want to continue with the Deletion ?", vbYesNo, GetAppTitle) = vbNo Then Exit Sub
        
        txtSQL = "DELETE FROM supplier_detail WHERE type = '" & cmbLook.List(cmbLook.ListIndex) & "'"
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then Exit Sub
        
        cmbLook.RemoveItem cmbLook.ListIndex
        If cmbLook.ListCount > 0 Then
            Call cmbLook_Click
        End If
        
    Case 2:     'Modify Category
        With cib
            .BoxCaption = "Modify Amenity Category"
            .BoxPromptText = "Change the Category Code:"
            .BoxDataType = ibxText
            .ShowDataTypeDescription = False
            .InputBoxValue cmbLook.List(cmbLook.ListIndex), inCat$, m
        End With
        If m = vbCancel Then Exit Sub
        If Len(Trim$(inCat)) > 0 Then
            inCat = UCase$(Trim$(inCat))
            If cmbLook.List(cmbLook.ListIndex) <> inCat Then
                txtSQL$ = "UPDATE supplier_detail SET type = '" & FixQuote(inCat) & "' WHERE type = '" & cmbLook.List(cmbLook.ListIndex) & "'"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then Exit Sub
            
                cmbLook.List(cmbLook.ListIndex) = inCat
            End If
        End If
    Case 4:   'add row
        gMODIFY = False
        LoadVBForm frmAddSupDetail
        frmAddSupDetail.Caption = "Add " & frmAddSupDetail.Caption

        txtSQL$ = "select max(id) from supplier_detail where supplier_id = 0 AND type = '" & cmbLook.List(cmbLook.ListIndex) & "'"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            If Not vb6IsNull(RECSET(0).Fields(0).Value) Then
                frmAddSupDetail.txtItem(0).Text = Trim$(Str(RECSET(0).Fields(0).Value + 1))
            Else
                frmAddSupDetail.txtItem(0).Text = "1"
            End If
        End If
        
        gCHANGE = False
        frmAddSupDetail.Show vbModal  'modal
        If gCHANGE Then Call cmbLook_Click

    Case 5:   'delete row
        If Len(Trim$(grdDict.TextMatrix(grdDict.Row, 1))) < 1 Then Exit Sub
        If MsgBox("It is highly recommended that you Do Not delete this item. Are you absolutely sure you want to continue with the Deletion ?", vbYesNo, GetAppTitle) = vbNo Then Exit Sub
        
        'delete data
        grdDict.col = 0
        txtSQL$ = "DELETE FROM supplier_detail WHERE id = " & grdDict.Text & " and type = '" & cmbLook.List(cmbLook.ListIndex) & "'"
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then Exit Sub

        grdDict.col = 1
        grdDict.ColSel = 2
        grdDict.clip = ""
        
    Case 6:   'gMODIFY row
        If Len(Trim$(grdDict.TextMatrix(grdDict.Row, 1))) < 1 Then Exit Sub
        
        grdDict.col = 0
        
        gMODIFY = True
        LoadVBForm frmAddSupDetail
        frmAddSupDetail.Caption = "Modify " & frmAddSupDetail.Caption
        
        For i = 0 To 2
            grdDict.col = i
            frmAddSupDetail.txtItem(i).Text = grdDict.Text
        Next i
        
        frmAddSupDetail.lbl(0).enabled = False
        frmAddSupDetail.txtItem(0).enabled = False
        frmAddSupDetail.Show vbModal  'modal
    
    End Select


End Sub
