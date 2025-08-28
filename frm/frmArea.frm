VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmArea 
   Caption         =   "Areas"
   ClientHeight    =   8145
   ClientLeft      =   1485
   ClientTop       =   915
   ClientWidth     =   10035
   LinkTopic       =   "Form1"
   ScaleHeight     =   8145
   ScaleWidth      =   10035
   Begin VB.ListBox lstTerrUnassigned 
      Height          =   2790
      Left            =   5160
      TabIndex        =   8
      Top             =   5160
      Width           =   4695
   End
   Begin VB.ListBox lstCustUnassigned 
      Height          =   2790
      Left            =   240
      TabIndex        =   6
      Top             =   5160
      Width           =   4575
   End
   Begin VB.CommandButton btnClose 
      Caption         =   "&Close"
      Height          =   375
      Left            =   8760
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1200
      Width           =   1095
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Add ..."
      Height          =   375
      Index           =   0
      Left            =   7800
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   600
      Width           =   855
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Delete"
      Height          =   375
      Index           =   1
      Left            =   7800
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   1200
      Width           =   855
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Modify ..."
      Height          =   375
      Index           =   2
      Left            =   7800
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   1800
      Width           =   855
   End
   Begin MSFlexGridLib.MSFlexGrid grdDict 
      Height          =   4095
      Left            =   240
      TabIndex        =   4
      Top             =   480
      Width           =   7335
      _ExtentX        =   12938
      _ExtentY        =   7223
      _Version        =   393216
      AllowUserResizing=   3
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&Areas unassigned to territories:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   5160
      TabIndex        =   9
      Top             =   4800
      Width           =   2655
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&Areas unassigned to customers:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   240
      TabIndex        =   7
      Top             =   4800
      Width           =   2655
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   0
      X2              =   9960
      Y1              =   15
      Y2              =   15
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   9960
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&Areas:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   5
      Top             =   240
      Width           =   3135
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Print All Areas"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Print all areas unassigned to customers"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Print all areas unassigned to territories"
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
Attribute VB_Name = "frmArea"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim clp$
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub btnClose_Click()

    Call flemnu_Click(3)
    
End Sub

Private Sub btnsel_Click(Index As Integer)

    Call edtmnu_Click(Index)

End Sub
Sub LoadAreas()

Dim i As Integer
Dim j As Integer
Dim rcds&
Dim txtSQL$
    
    'clear grid
    grdDict.clear
    grdDict.row = 0
    grdDict.rowsel = grdDict.Rows - 1
    grdDict.col = 0
    grdDict.ColSel = grdDict.Cols - 1

    grdDict.clip = clp$

    txtSQL$ = "SELECT area_id, area_name FROM area WHERE company_code = " & gCoID & " AND office_id = " & gOffID & " ORDER BY area_name"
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
            For j = 0 To 1
                grdDict.col = j
                If Not vb6IsNull(RECSET(0).fields(j).Value) Then
                    grdDict.Text = RECSET(0).fields(j).Value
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

End Sub


Private Sub edtmnu_Click(Index As Integer)
Dim i As Integer
Dim txtSQL$
    
    Select Case Index
    Case 0:   'add row
        gMODIFY = False
        LoadVBForm frmAddArea
        frmAddArea.Caption = "Add " & frmAddArea.Caption

        txtSQL$ = "SELECT max(area_id) FROM area"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            
            If Not vb6IsNull(RECSET(0).fields(0).Value) Then
                frmAddArea!txtItem(0).Text = Trim$(Str(RECSET(0).fields(0).Value + 1))
            Else
                frmAddArea!txtItem(0).Text = "1"
            End If
        End If
        
        gCHANGE = False
        frmAddArea.Show vbModal  'modal

    Case 1:   'delete row
        grdDict.row = grdDict.rowsel
        grdDict.col = 0
        If Len(Trim$(grdDict.Text)) < 1 Then Exit Sub
        
        If MsgBox("Deleting this area will also remove any associations a customer has with this area." & vbCrLf & "Are you absolutely sure you want to continue with the Deletion ?", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If
        
        'Delete record from area table
        'NOTE : The table "Area" has a trigger to also delete records in the file "Customer_Areas"
        txtSQL$ = "DELETE FROM area WHERE area_id = " & grdDict.Text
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
        LoadVBForm frmAddArea
        frmAddArea.Caption = "Modify " & frmAddArea.Caption
        
        For i = 0 To 1
            grdDict.col = i
            frmAddArea.txtItem(i).Text = grdDict.Text
        Next i
        
        frmAddArea!lbl(0).enabled = False
        frmAddArea!txtItem(0).enabled = False
        frmAddArea.Show vbModal  'modal
    
    End Select
    
    'Load all areas
    Call LoadAreas
    
    'Load areas which are not currently assigned to customers
    txtSQL$ = "SELECT area_id, area_name FROM area_cust_unassigned_view WHERE company_code = " & gCoID & " AND office_id = " & gOffID & " ORDER BY area_name"
    Call LoadBox(lstCustUnassigned, txtSQL$, 0)
    
    'Load areas which are not currently assigned to territories
    txtSQL$ = "SELECT area_id, area_name FROM area_terr_unassigned_view WHERE company_code = " & gCoID & " AND office_id = " & gOffID & " ORDER BY area_name"
    Call LoadBox(lstTerrUnassigned, txtSQL$, 0)

End Sub

Private Sub flemnu_Click(Index As Integer)
Dim frmTxt$
Dim frmGrpTxt$
Dim sort() As String
Dim subfrmTxt() As String
Dim param() As String
Dim rptTitle As String
Dim rptName As String
    
frmTxt$ = ""
frmGrpTxt = ""
ReDim param(2)
ReDim sort(0)
ReDim subfrmTxt(0)

Select Case Index

    Case 0: 'print
        ReDim param(2)
        param(1) = CStr(gCoID)
        param(2) = CStr(gOffID)
        rptTitle = "List of Areas"
        rptName = gRPTDIR & "area.rpt"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    Case 1: 'print
        ReDim param(2)
        param(1) = CStr(gCoID)
        param(2) = CStr(gOffID)
        rptTitle = "List of Unassigned Areas to Customers"
        rptName = gRPTDIR & "Area_Cust_Unassigned.rpt"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    Case 2: 'print
        ReDim param(2)
        param(1) = CStr(gCoID)
        param(2) = CStr(gOffID)
        rptTitle = "List of Unassigned Areas to Territories"
        rptName = gRPTDIR & "Area_Terr_Unassigned.rpt"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    Case 3: 'unload me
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
    
    Me.btnsel(0).enabled = prvModify
    Me.btnsel(1).enabled = prvDelete
    Me.btnsel(2).enabled = prvModify
    Me.edtmnu(0).enabled = prvModify
    Me.edtmnu(1).enabled = prvDelete
    Me.edtmnu(2).enabled = prvModify
    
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
    
    'Load all areas
    Call LoadAreas
    
    'Load areas which are not currently assigned to customers
    txtSQL$ = "SELECT area_id, area_name FROM area_cust_unassigned_view WHERE company_code = " & gCoID & " AND office_id = " & gOffID & " ORDER BY area_name"
    Call LoadBox(lstCustUnassigned, txtSQL$, 0)
    
    'Load areas which are not currently assigned to territories
    txtSQL$ = "SELECT area_id, area_name FROM area_terr_unassigned_view WHERE company_code = " & gCoID & " AND office_id = " & gOffID & " ORDER BY area_name"
    Call LoadBox(lstTerrUnassigned, txtSQL$, 0)
    
    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub grdDict_DblClick()
    
    Call edtmnu_Click(2)

End Sub
