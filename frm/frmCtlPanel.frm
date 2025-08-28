VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmCtlPanel 
   Caption         =   "Reports Control Panel"
   ClientHeight    =   5670
   ClientLeft      =   510
   ClientTop       =   1695
   ClientWidth     =   10815
   LinkTopic       =   "Form1"
   ScaleHeight     =   5670
   ScaleWidth      =   10815
   Begin VB.ComboBox cmbSelect 
      Height          =   315
      Left            =   4080
      TabIndex        =   7
      Text            =   "cmbSelect"
      Top             =   360
      Width           =   2535
   End
   Begin VB.Frame Frame1 
      Caption         =   "Select by:"
      Height          =   735
      Left            =   240
      TabIndex        =   4
      Top             =   240
      Width           =   2535
      Begin VB.OptionButton opt 
         Caption         =   "Office"
         Height          =   255
         Index           =   1
         Left            =   1440
         TabIndex        =   6
         Top             =   240
         Width           =   855
      End
      Begin VB.OptionButton opt 
         Caption         =   "Report"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   5
         Top             =   240
         Width           =   975
      End
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Modify"
      Height          =   375
      Index           =   2
      Left            =   9720
      TabIndex        =   3
      Top             =   5160
      Width           =   975
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Delete"
      Height          =   375
      Index           =   1
      Left            =   8640
      TabIndex        =   2
      Top             =   5160
      Width           =   975
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Add"
      Height          =   375
      Index           =   0
      Left            =   7560
      TabIndex        =   1
      Top             =   5160
      Width           =   975
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid grdRpt 
      Height          =   3975
      Left            =   120
      TabIndex        =   0
      Top             =   1080
      Width           =   10575
      _ExtentX        =   18653
      _ExtentY        =   7011
      _Version        =   393216
      AllowUserResizing=   1
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Report:"
      Height          =   255
      Left            =   2880
      TabIndex        =   8
      Top             =   390
      Width           =   1095
   End
End
Attribute VB_Name = "frmCtlPanel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim txtSQL$
Dim Loading As Boolean


Private Sub cmbSelect_Click()
Dim clp$

    If opt(0).Value = True Then    'select by report
        txtSQL$ = "SELECT rpt_name,description, office_name, department, ptrDriver, ptrName, ptrPort, pOrient, pSource, rpt_file, office_id, dept_id FROM auto_rpt_view WHERE rpt_name = '" & cmbSelect.ItemData(cmbSelect.ListIndex) & "' ORDER BY office_name, department"
    ElseIf opt(1).Value = True Then     'select by office
        txtSQL$ = "SELECT rpt_name,description, office_name, department, ptrDriver, ptrName, ptrPort, pOrient, pSource, rpt_file, office_id, dept_id   FROM auto_rpt_view WHERE office_id = " & cmbSelect.ItemData(cmbSelect.ListIndex) & " ORDER BY office_name, department, rpt_name"
    End If
    
    clp$ = "Description" & vbTab & "Office" & vbTab & "Department" & vbTab & "Printer Driver" & vbTab & "Printer Name" & vbTab & "Printer Port" & vbTab & "Paper Orientation" & vbTab & "Paper Source" & vbTab & "file" & vbTab & "Office" & vbTab & "Dept"
    Call LoadHGrid(grdRpt, txtSQL$, clp$)

End Sub

Private Sub cmdMain_Click(Index As Integer)
Dim i As Integer
Dim reply&

    Select Case Index:
    Case 0: 'add
        LoadVBForm frmAddPrinter
        If gCHANGE = True Then
            'Call btnsel_Click(Me.Tag)
            gCHANGE = False
        End If
        frmAddPrinter.Show vbModal
        Unload frmAddPrinter
    
    Case 1: 'delete
            If grdRpt.row <= 0 Then Exit Sub

'            For i = grdRpt.Row To grdRpt.RowSel
'                If grdRpt.Rows = grdRpt.FixedRows + 1 Then
'                    grdRpt.Rows = grdRpt.FixedRows + 2
'                    grdRpt.RemoveItem (i)
'                Else
'                    grdRpt.RemoveItem (i)
'                End If
'            Next i
'
'            If grdRpt.Rows <= 2 Then
'                grdRpt.Rows = 2
'            Else
'                grdRpt.Rows = grdRpt.Rows + 1
'            End If
'            grdRpt.Row = 1
'            grdRpt.Col = 1
        reply& = MsgBox("Are you sure you wish to delete " & grdRpt.TextMatrix(grdRpt.row, 1) & " for "", ", vbYesNo, GetAppTitle)
        If reply& = vbYes Then
            txtSQL$ = "DELETE FROM auto_rpt WHERE rpt_name = " & grdRpt.RowData(grdRpt.row) & " AND office_id = " & grdRpt.TextMatrix(grdRpt.row, 10) & " AND department_id = " & grdRpt.TextMatrix(grdRpt.row, 11)
            If ATTEMPT(0, TRANSACTION, txtSQL$, True) < 0 Then
                Call MsgBox("Delete failed", vbOKOnly, GetAppTitle)
            End If
        End If
    Case 2: 'modify
        If Len(grdRpt.TextMatrix(grdRpt.row, 1)) < 1 Then Exit Sub  'if no report selected
        LoadVBForm frmAddPrinter
        gMODIFY = True
        frmAddPrinter.Show vbModal
        If gCHANGE = True Then
            'btnsel_Click (Me.Tag)
            gCHANGE = False
        End If
        Unload frmAddPrinter
        gMODIFY = False
    
    End Select
    
    Call cmbSelect_Click

End Sub


Private Sub Form_Activate()
    If gDBIdx <> 0 Then
        MsgBox "You must be signed onto the LIVE database to run this option.", vbInformation, GetAppTitle
        Unload Me
    End If
End Sub

Private Sub Form_Load()

    Loading = True

'load Report grid
    grdRpt.Cols = 12
    grdRpt.ColWidth(0) = 100    'Rpt_name
    grdRpt.ColWidth(1) = 1200   'Report Description
    grdRpt.ColWidth(2) = 1200   'Office
    grdRpt.ColWidth(3) = 1200   'Department
    grdRpt.ColWidth(4) = 1500   'Printer Driver
    grdRpt.ColWidth(5) = 2500   'Printer Name
    grdRpt.ColWidth(6) = 1000   'Printer Port
    grdRpt.ColWidth(7) = 2000   'File Name
    grdRpt.ColWidth(8) = 1600   'Paper Orientation
    grdRpt.ColWidth(9) = 1600   'Paper Source
    grdRpt.ColWidth(10) = 0     'Office ID
    grdRpt.ColWidth(11) = 0     'Dept ID

    
    opt(0).Value = True
    
    Loading = False
    
End Sub


Private Sub opt_Click(Index As Integer)

    Select Case Index:
    Case 0: 'by report
        txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'REPORT' and id > 0 ORDER BY description"
        Call LoadBox(cmbSelect, txtSQL$, 0)
    Case 1: 'by office
        'load offices box
        txtSQL$ = "SELECT office_id, office_name FROM office ORDER BY office_name"
        Call LoadBox(cmbSelect, txtSQL$, 1)
        txtSQL$ = "SELECT office_id FROM users where usr_id = '" & FixQuote(gUSRID) & "'"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Call ChooseItem(cmbSelect, (RECSET(0)("office_id")))
        Else
            Call ChooseItem(cmbSelect, 0)
        End If
    End Select

    'Call cmbSelect_Click
    
End Sub


