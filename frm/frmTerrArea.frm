VERSION 5.00
Begin VB.Form frmTerrArea 
   Caption         =   "Assign Areas to Territories"
   ClientHeight    =   7455
   ClientLeft      =   165
   ClientTop       =   735
   ClientWidth     =   10275
   LinkTopic       =   "Form1"
   ScaleHeight     =   7455
   ScaleWidth      =   10275
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnsave 
      Caption         =   "Save"
      Enabled         =   0   'False
      Height          =   375
      Left            =   6720
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   6840
      Width           =   1215
   End
   Begin VB.CommandButton cmdMove 
      Caption         =   "<<<"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   1
      Left            =   4680
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   3000
      Width           =   735
   End
   Begin VB.CommandButton cmdMove 
      Caption         =   ">>>"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   0
      Left            =   4680
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   2280
      Width           =   735
   End
   Begin VB.ListBox lstTerrArea 
      Height          =   5130
      Left            =   5760
      TabIndex        =   5
      Top             =   1440
      Width           =   4335
   End
   Begin VB.ComboBox cmbTerritories 
      Height          =   315
      Left            =   5760
      TabIndex        =   4
      Text            =   "Combo1"
      Top             =   600
      Width           =   4335
   End
   Begin VB.CommandButton btnclose 
      Caption         =   "Close"
      Height          =   375
      Left            =   8520
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   6840
      Width           =   1215
   End
   Begin VB.ListBox lstAllAreas 
      Height          =   6300
      Left            =   120
      TabIndex        =   0
      Top             =   720
      Width           =   4335
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&Areas Assigned to this Territory:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   5760
      TabIndex        =   9
      Top             =   1080
      Width           =   2415
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   0
      X2              =   10080
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&List of Areas:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   3
      Top             =   360
      Width           =   1095
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   6720
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&Select a Territory:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   5760
      TabIndex        =   2
      Top             =   240
      Width           =   1335
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   0
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Reports"
      Index           =   1
      Begin VB.Menu rptmnu 
         Caption         =   "&Print Sales Reps and their Territories/Areas/Customers"
         Index           =   0
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Print Sales Reps and their Territories/Areas"
         Index           =   1
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Print Territories and their Areas/Customers"
         Index           =   2
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Print Territories and their Areas"
         Index           =   3
      End
   End
End
Attribute VB_Name = "frmTerrArea"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub btnClose_Click()
    Unload Me
End Sub

Private Sub btnSave_Click()
Dim i As Integer
Dim txtSQL$
   
    If cmbTerritories.ListIndex >= 0 Then
        'Delete previous areas assigned to this territory
        txtSQL$ = "DELETE FROM territory_areas WHERE territory_id = " & cmbTerritories.ItemData(cmbTerritories.ListIndex) & " AND company_code = " & gCoID & " AND office_id = " & gOffID
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) >= 0 Then
            'Insert new areas assigned to this territory
            For i = 0 To lstTerrArea.ListCount - 1
                txtSQL$ = "INSERT INTO territory_areas (company_code, office_id, territory_id, area_id) "
                txtSQL$ = txtSQL$ & "VALUES (" & gCoID & ", " & gOffID & ", " & cmbTerritories.ItemData(cmbTerritories.ListIndex) & ", " & lstTerrArea.ItemData(i) & ")"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    Call MsgBox("Areas were not saved! Inform Help Desk.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
            Next i
        End If
        Call MsgBox("Your data has been successfully Saved.", vbExclamation, GetAppTitle)
        btnsave.enabled = False
    End If
End Sub

Private Sub cmbTerritories_Click()
    Dim txtSQL$
    'Load assigned areas
    txtSQL$ = "SELECT area_id, area_name FROM territory_areas_view WHERE company_code = " & gCoID & " AND office_id = " & gOffID & " AND territory_id = " & cmbTerritories.ItemData(cmbTerritories.ListIndex) & " order by area_name"
    Call LoadBox(lstTerrArea, txtSQL, 0)
    btnsave.enabled = False

End Sub

Private Sub cmdMove_Click(Index As Integer)
Dim i As Integer
    btnsave.enabled = True
    Select Case Index
        Case 0:
            If lstAllAreas.ListCount <= 0 Then Exit Sub
            'Check if area already exists in this territory
            For i = 0 To lstTerrArea.ListCount - 1
                If lstAllAreas.Text = lstTerrArea.List(i) Then
                    Call MsgBox("Area already exists in this territory!", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
            Next i
            lstTerrArea.AddItem lstAllAreas.List(lstAllAreas.ListIndex)
            lstTerrArea.ItemData(lstTerrArea.NewIndex) = lstAllAreas.ItemData(lstAllAreas.ListIndex)
            
        Case 1:
            If lstTerrArea.ListCount <= 0 Then Exit Sub
            If lstTerrArea.ListIndex < 0 Then Exit Sub
            lstTerrArea.RemoveItem lstTerrArea.ListIndex
    End Select
End Sub

Private Sub flemnu_Click(Index As Integer)
    Select Case Index
    Case 0: 'close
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
End Sub

Private Sub Form_Load()
Dim txtSQL$

    'Load all areas
    txtSQL$ = "SELECT area_id, area_name FROM area WHERE company_code = " & gCoID & " AND office_id = " & gOffID & " ORDER BY area_name"
    Call LoadBox(lstAllAreas, txtSQL, 0)
    
    'Load all territories
    txtSQL$ = "SELECT territory_id, territory_name FROM territory WHERE company_code = " & gCoID & " AND office_id = " & gOffID & " ORDER BY territory_name"
    Call LoadBox(cmbTerritories, txtSQL, 0)
    
    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub rptmnu_Click(Index As Integer)
Dim frmTxt$
Dim frmGrpTxt$
Dim rptName As String
Dim rptTitle As String
Dim sort() As String
Dim subfrmTxt() As String
Dim param() As String

    Select Case Index
    Case 0: 'print sales reps/territories/areas/customers
        ReDim sort(0)
        ReDim subfrmTxt(0)
        ReDim param(2)
        param(1) = CStr(gCoID)
        param(2) = CStr(gOffID)
        rptName = gRPTDIR & "salesrep_terr_area_cust.rpt"
        rptTitle = "List of Sales Reps and their Territories and Areas and Customers"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    Case 1: 'print sales reps/territories/areas
        ReDim sort(0)
        ReDim subfrmTxt(0)
        ReDim param(2)
        param(1) = CStr(gCoID)
        param(2) = CStr(gOffID)
        rptName = gRPTDIR & "sales_rep_territories_areas.rpt"
        rptTitle = "List of Sales Reps and their Territories and Areas"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    Case 2: 'print territories/areas/customers
        ReDim sort(0)
        ReDim subfrmTxt(0)
        ReDim param(2)
        param(1) = CStr(gCoID)
        param(2) = CStr(gOffID)
        rptName = gRPTDIR & "terr_area_cust.rpt"
        rptTitle = "List of Territories and their Areas and Customers"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    Case 3: 'print territories/areas
        ReDim sort(0)
        ReDim subfrmTxt(0)
        ReDim param(2)
        param(1) = CStr(gCoID)
        param(2) = CStr(gOffID)
        rptName = gRPTDIR & "terr_area.rpt"
        rptTitle = "List of Territories and their Areas"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    End Select

End Sub
