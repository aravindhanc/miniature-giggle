VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmTerritory 
   Caption         =   "Sales Representative Territories"
   ClientHeight    =   7095
   ClientLeft      =   1725
   ClientTop       =   1155
   ClientWidth     =   9720
   LinkTopic       =   "Form1"
   ScaleHeight     =   7095
   ScaleWidth      =   9720
   Begin VB.ListBox lstUnassigned 
      Height          =   5715
      Left            =   5160
      TabIndex        =   6
      Top             =   720
      Width           =   4335
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Add ..."
      Height          =   375
      Index           =   0
      Left            =   300
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   6600
      Width           =   855
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Delete"
      Height          =   375
      Index           =   1
      Left            =   1500
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   6600
      Width           =   855
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Modify ..."
      Height          =   375
      Index           =   2
      Left            =   2700
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   6600
      Width           =   855
   End
   Begin VB.CommandButton btnAdm 
      Caption         =   "Close"
      Height          =   375
      Left            =   6960
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   6600
      Width           =   1215
   End
   Begin MSFlexGridLib.MSFlexGrid grdDict 
      Height          =   5775
      Left            =   120
      TabIndex        =   4
      Top             =   720
      Width           =   4935
      _ExtentX        =   8705
      _ExtentY        =   10186
      _Version        =   393216
      AllowUserResizing=   3
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&List of Unassigned Territories:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   5160
      TabIndex        =   7
      Top             =   480
      Width           =   2175
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   0
      X2              =   9600
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   5760
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&List of Territories:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   5
      Top             =   480
      Width           =   1695
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Print All Territories"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Print All Unassigned Territories"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Edit"
      Index           =   1
      Begin VB.Menu edtmnu 
         Caption         =   "&Copy"
         Index           =   0
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   2
      Begin VB.Menu optmnu 
         Caption         =   "&Add..."
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Delete"
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Modify..."
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmTerritory"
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

Private Sub btnAdm_Click()
    Unload Me
End Sub
Private Sub btnsel_Click(Index As Integer)
    Call optmnu_Click(Index)
End Sub
Private Sub edtmnu_Click(Index As Integer)
    
    Select Case Index
    Case 0:  'copy
        If TypeOf Screen.ActiveControl Is TextBox Then
            Clipboard.SetText Screen.ActiveControl.SelText
        End If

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
Case 0:
    ReDim param(2)
    param(1) = CStr(gCoID)
    param(2) = CStr(gOffID)
    ReDim sort(0)
    ReDim subfrmTxt(0)
    frmTxt = ""
    frmGrpTxt = ""
    rptName = gRPTDIR & "territory.rpt"
    rptTitle = "List of Sales Rep Territories"
    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    
Case 1: 'print
    ReDim param(2)
    param(1) = CStr(gCoID)
    param(2) = CStr(gOffID)
    ReDim sort(0)
    ReDim subfrmTxt(0)
    frmTxt = ""
    frmGrpTxt = ""
    rptName = gRPTDIR & "territory_unassigned.rpt"
    rptTitle = "List of Unassigned Sales Rep Territories"
    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())

Case 2: 'close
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
    Me.optmnu(0).enabled = prvModify
    Me.optmnu(1).enabled = prvDelete
    Me.optmnu(2).enabled = prvModify
    Me.edtmnu(0).enabled = prvModify
    
End Sub
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    'ctrl-c key for copying
    If Shift = 2 Then  'ctrl key
        If KeyCode = 67 Then   'C character
            If prvModify Then Call optmnu_Click(0)
        End If
    End If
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
    grdDict.ColWidth(1) = 4500
    grdDict.col = 1
    grdDict.Text = "Territory Name"

    clp$ = "Id" & vbTab & "Territory Name"
    
    Call LOADTERRITORY

    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub grdDict_DblClick()
    If prvModify Then Call optmnu_Click(2)
End Sub
Private Sub grdDict_GotFocus()
    edtmnu(0).enabled = True
End Sub
Private Sub LOADTERRITORY()
Dim txtSQL$
    
    'Set column widths
    grdDict.Cols = 3
    grdDict.ColWidth(0) = 0         'Nothing
    grdDict.ColWidth(1) = 400       'ID
    grdDict.ColWidth(2) = 4000      'Territory Name

    'Load territory names
    txtSQL$ = "SELECT 0, territory_id, territory_name FROM territory WHERE company_code = " & gCoID & " AND office_id = " & gOffID & " ORDER BY territory_id"
    Call CLEARGrid(grdDict, "ID" & vbTab & "Territory")
    Call LoadGrid(grdDict, txtSQL$, "ID" & vbTab & "Territory")

    'display first row
    grdDict.TopRow = 1

    'make first data cell the active cell
    grdDict.row = 1
    grdDict.col = 1

    'Load unassigned territory names
    txtSQL$ = "SELECT territory_id, territory_name FROM territory_unassigned_view WHERE company_code = " & gCoID & " AND office_id = " & gOffID & " ORDER BY territory_name"
    Call LoadBox(lstUnassigned, txtSQL, 0)

End Sub

Private Sub optmnu_Click(Index As Integer)
Dim i As Integer
Dim txtSQL$
    
    Select Case Index
    Case 0:   'add row
        gMODIFY = False
        LoadVBForm frmAddTerritory
        frmAddTerritory.Caption = "Add " & frmAddTerritory.Caption

        txtSQL$ = "select max(territory_id) from territory"
        If ATTEMPT(0, QUERY, txtSQL$, True) >= 0 Then
            If Not vb6IsNull(RECSET(0).fields(0).Value) Then
                frmAddTerritory!txtItem(0).Text = Trim$(Str(RECSET(0).fields(0).Value + 1))
            Else
                frmAddTerritory!txtItem(0).Text = "1"
            End If
        End If
        
        gCHANGE = False
        frmAddTerritory.Show vbModal  'modal

    Case 1:   'delete row
        grdDict.row = grdDict.rowsel
        grdDict.col = 2
        If Len(Trim$(grdDict.Text)) < 1 Then Exit Sub
        
        If MsgBox("Deleting this territory will ALSO DELETE ALL AREAS associated with it." & vbCrLf & "AND any associations a sales rep may have with it." & vbCrLf & "Are you absolutely sure you want to continue with the Deletion ?", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If
        
        grdDict.col = 1
        
        'Delete the territory
        'NOTE: The file "Territory" contains a trigger which also delete records in the files "Area" & "User_Territories"
        txtSQL$ = "DELETE FROM territory WHERE territory_id = " & grdDict.Text
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then Exit Sub
        
    Case 2:   'gMODIFY row
        grdDict.row = grdDict.rowsel
        grdDict.col = 1
        If Len(Trim$(grdDict.Text)) < 1 Then Exit Sub
        
        gMODIFY = True
        LoadVBForm frmAddTerritory
        frmAddTerritory.Caption = "Modify " & frmAddTerritory.Caption
                
        grdDict.col = 1
        frmAddTerritory.txtItem(0).Text = grdDict.Text
        grdDict.col = 2
        frmAddTerritory.txtItem(1).Text = grdDict.Text
        
        frmAddTerritory!lbl(0).enabled = False
        frmAddTerritory!txtItem(0).enabled = False
        frmAddTerritory.Show vbModal  'modal
    
    End Select
    Call LOADTERRITORY

End Sub


