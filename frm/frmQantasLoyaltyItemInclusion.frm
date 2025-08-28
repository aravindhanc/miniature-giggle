VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form frmQantasLoyaltyItemInclusion 
   Caption         =   "Qantas Loyalty Inclusion Rules"
   ClientHeight    =   8220
   ClientLeft      =   225
   ClientTop       =   855
   ClientWidth     =   12405
   LinkTopic       =   "Form1"
   ScaleHeight     =   8220
   ScaleWidth      =   12405
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnModify 
      Caption         =   "Modify ..."
      Height          =   375
      Left            =   9840
      TabIndex        =   8
      Top             =   240
      Width           =   1095
   End
   Begin VB.CommandButton btnClose 
      Caption         =   "Close"
      Height          =   375
      Left            =   11040
      TabIndex        =   7
      Top             =   240
      Width           =   1095
   End
   Begin VB.CommandButton btnAdd 
      Caption         =   "Add ..."
      Height          =   375
      Left            =   7440
      TabIndex        =   6
      Top             =   240
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Caption         =   "Filter Documents"
      Height          =   615
      Left            =   240
      TabIndex        =   2
      Top             =   0
      Width           =   3015
      Begin VB.OptionButton optFilterOpenClosedAll 
         Caption         =   "All"
         Height          =   255
         Index           =   2
         Left            =   2280
         TabIndex        =   5
         Top             =   240
         Width           =   615
      End
      Begin VB.OptionButton optFilterOpenClosedAll 
         Caption         =   "Open"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   4
         Top             =   240
         Value           =   -1  'True
         Width           =   855
      End
      Begin VB.OptionButton optFilterOpenClosedAll 
         Caption         =   "Closed"
         Height          =   255
         Index           =   1
         Left            =   1200
         TabIndex        =   3
         Top             =   240
         Width           =   1095
      End
   End
   Begin VB.CommandButton btnDelete 
      Caption         =   "Delete"
      Height          =   375
      Left            =   8640
      TabIndex        =   1
      Top             =   240
      Width           =   1095
   End
   Begin MSComctlLib.ListView lstInclusionRule 
      Height          =   7095
      Left            =   240
      TabIndex        =   0
      Top             =   840
      Width           =   11895
      _ExtentX        =   20981
      _ExtentY        =   12515
      View            =   3
      LabelWrap       =   -1  'True
      HideSelection   =   0   'False
      AllowReorder    =   -1  'True
      FullRowSelect   =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      NumItems        =   0
   End
   Begin MSFlexGridLib.MSFlexGrid grdExport 
      Height          =   2295
      Left            =   480
      TabIndex        =   9
      Top             =   5520
      Width           =   11415
      _ExtentX        =   20135
      _ExtentY        =   4048
      _Version        =   393216
      FixedCols       =   0
      AllowUserResizing=   1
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
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu optmnu 
         Caption         =   "&Add"
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Delete"
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Modify"
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Reports"
      Index           =   2
      Begin VB.Menu rptmnu 
         Caption         =   "&Export Calculation Rules"
         Index           =   0
         Visible         =   0   'False
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Export Inclusion Rules"
         Index           =   1
      End
   End
End
Attribute VB_Name = "frmQantasLoyaltyItemInclusion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' dc-mod APP-6402 2018-07-17 Qantas Points Maintenance Tables

Option Explicit

Dim Loading             As Boolean
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean
Dim CurrIdx             As Integer

Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub btnsel_Click()

    Call flemnu_Click(0)
    
End Sub


Private Sub btnAdd_Click()

    If prvModify Then Call optmnu_Click(0)
    
End Sub

Private Sub btnClose_Click()

    Unload Me
    
End Sub

Private Sub btnDelete_Click()

    If prvDelete Then Call optmnu_Click(1)
    
End Sub

Private Sub btnModify_Click()

    If prvModify Then Call optmnu_Click(2)
    
End Sub

Private Sub flemnu_Click(Index As Integer)

    Unload Me
    
End Sub

Private Sub Form_Activate()
On Error Resume Next

    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If
    prvDelete = (gSecureCode = "ISYS")
    
    Me.optmnu(0).enabled = prvModify
    Me.optmnu(1).enabled = prvDelete
    Me.optmnu(2).enabled = prvModify
    btnAdd.enabled = prvModify
    btnDelete.enabled = prvDelete
    btnModify.enabled = prvModify
    
End Sub

Private Sub Form_Load()

    lstInclusionRule.Sorted = False
    lstInclusionRule.SortKey = 0
    
    lstInclusionRule.ColumnHeaders.Add , , "", 0
    lstInclusionRule.ColumnHeaders.Add , , "ID", 500
    lstInclusionRule.ColumnHeaders.Add , , "Description", 4000
    lstInclusionRule.ColumnHeaders.Add , , "Contract Type", 1500
    lstInclusionRule.ColumnHeaders.Add , , "Room Type", 1500
    lstInclusionRule.ColumnHeaders.Add , , "Package", 1500
    lstInclusionRule.ColumnHeaders.Add , , "Package Exclusions", 1500
    lstInclusionRule.ColumnHeaders.Add , , "Contract", 1500
    lstInclusionRule.ColumnHeaders.Add , , "Contract Exclusions", 1500
    lstInclusionRule.ColumnHeaders.Add , , "Promotion", 1500
    lstInclusionRule.ColumnHeaders.Add , , "Promotion Exclusions", 1500
    lstInclusionRule.ColumnHeaders.Add , , "Status", 1500
    CurrIdx = 0
    
    Call loadInclusionRules
    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub lstInclusionRule_BeforeLabelEdit(Cancel As Integer)

    Cancel = True
    
End Sub

Private Sub lstInclusionRule_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)

    lstInclusionRule.SortKey = ColumnHeader.SubItemIndex
    If lstInclusionRule.SortOrder = lvwAscending Then
        lstInclusionRule.SortOrder = lvwDescending
    Else
        lstInclusionRule.SortOrder = lvwAscending
    End If
    Call loadInclusionRules
        
End Sub
Private Sub lstInclusionRule_DblClick()

    If prvModify Then Call optmnu_Click(2)
    
End Sub

Private Sub lstInclusionRule_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)

    If Button = vbRightButton Then
        PopupMenu mnu(1)
    End If
    
End Sub

Private Sub optFilterOpenClosedAll_Click(Index As Integer)

    Call loadInclusionRules
    
End Sub

Private Sub optmnu_Click(Index As Integer)
Dim txtSQL$
Dim iB As Integer
    
    CurrIdx = 0
    
    Select Case Index
    Case 0:     'Add
        gMODIFY = True
        gCHANGE = False
        
        LoadVBForm frmQantasLoyaltyItemInclusionModify
        frmQantasLoyaltyItemInclusionModify.Tag = Me.Tag
        frmQantasLoyaltyItemInclusionModify.SelectedID = "0"
        frmQantasLoyaltyItemInclusionModify.Caption = frmQantasLoyaltyItemInclusionModify.Caption & " - New"
        frmQantasLoyaltyItemInclusionModify.Show vbModal
        
        If gCHANGE Then
            Call loadInclusionRules
        End If
    Case 1:     'Delete
        If lstInclusionRule.SelectedItem Is Nothing Then Exit Sub
        
        gCHANGE = False
        gMODIFY = True
                    
        If MsgBox("Are you sure you want to delete Inclusion Rule #" & Trim(lstInclusionRule.ListItems(lstInclusionRule.SelectedItem.Index).subItems(1)) & "?", vbYesNo, "Delete") = vbNo Then Exit Sub
        txtSQL$ = "DELETE FROM QFF_PointsItemInclusion WHERE ID = " & Trim(lstInclusionRule.ListItems(lstInclusionRule.SelectedItem.Index).subItems(1))
        
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            iB = MsgBox("Record could not be deleted", vbCritical, GetAppTitle)
        Else
            Call loadInclusionRules
        End If
    Case 2:     'Modify
        If lstInclusionRule.SelectedItem Is Nothing Then Exit Sub
        
        gMODIFY = True
        gCHANGE = False
        
        CurrIdx = lstInclusionRule.SelectedItem.Index
         frmQantasLoyaltyItemInclusionModify.Tag = Me.Tag
        frmQantasLoyaltyItemInclusionModify.SelectedID = lstInclusionRule.ListItems(lstInclusionRule.SelectedItem.Index).subItems(1)
        frmQantasLoyaltyItemInclusionModify.Caption = frmQantasLoyaltyItemInclusionModify.Caption & " - #" & lstInclusionRule.ListItems(lstInclusionRule.SelectedItem.Index).subItems(1)
        LoadVBForm frmQantasLoyaltyItemInclusionModify
        frmQantasLoyaltyItemInclusionModify.Show vbModal
        
        If gCHANGE Then
            Call loadInclusionRules
        End If
    End Select
    gCHANGE = False
    
End Sub

Private Sub rptmnu_Click(Index As Integer)

    Call ExportTable

End Sub


Private Sub ExportTable()
Dim xlObject    As Excel.application
Dim xlWB        As Excel.Workbook
Dim txtSQL      As String
Dim i       As Integer
Dim clp     As String

Set xlObject = New Excel.application
Set xlWB = xlObject.Workbooks.Add

    txtSQL = "Select Id [RowId], * From vw_QFF_PointsItemInclusion"
    If optFilterOpenClosedAll(0).Value Then '*** Show Open
        txtSQL = txtSQL & " WHERE Status = 'Open'"
    ElseIf optFilterOpenClosedAll(1).Value Then '*** Show Closed
        txtSQL = txtSQL & " WHERE Status = 'Closed'"
    End If
    
    grdExport.clear
    If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
        If RECSET(0).RecordCount > 0 Then
            With grdExport
                .Cols = 2
                .Rows = 2
                .FixedRows = 1
                .FixedCols = 1
                .col = 0
                .row = 0
                RECSET(0).MoveFirst
                clp = ""
                For i = 1 To RECSET(0).fields.count - 1
                    clp = clp & RECSET(0).fields(i).Name & vbTab
                    .Cols = .Cols + 1
                Next i
                .Cols = .Cols - 1
            End With
            Call LoadGrid(grdExport, txtSQL, clp$)
            
            ' *******************************************************************************
            ' Export excel
            Clipboard.clear             'Clear the Clipboard
            
            With grdExport
                .col = 1                'From first column
                .row = 0                'From first Row (header)
                .ColSel = .Cols - 1     'Select all columns
                .rowsel = .Rows - 1     'Select all rows
                Clipboard.SetText .clip 'Send to Clipboard
            End With
            
            With xlObject.ActiveWorkbook.ActiveSheet
                .Range("A1").Select     'Select Cell A1 (will paste from here, to different cells)
                .Paste                  'Paste clipboard contents
            End With
            
            ' This makes Excel visible
            xlObject.Visible = True
            ' *******************************************************************************
            
        End If
    End If
End Sub

Private Sub loadInclusionRules()
Dim txtSQL$

    lstInclusionRule.ListItems.clear

    txtSQL$ = "SELECT Id, Description, SupplierTypeId, RoomTypeId, PackageId, Excl_PackageId, ContractId, Excl_ContractId, PromotionId, Excl_PromotionId, Status "
    txtSQL$ = txtSQL$ & " FROM vw_QFF_PointsItemInclusion"
    If optFilterOpenClosedAll(0).Value Then '*** Show Open
        txtSQL$ = txtSQL$ & " WHERE Status = 'Open'"
    ElseIf optFilterOpenClosedAll(1).Value Then '*** Show Closed
        txtSQL$ = txtSQL$ & " WHERE Status = 'Closed'"
    End If
    Call BuildSortOrderSQL(txtSQL$)
    
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        Do Until RECSET(0).EOF
            lstInclusionRule.ListItems.Add
            lstInclusionRule.ListItems(lstInclusionRule.ListItems.count).subItems(1) = RECSET(0)("Id")
            lstInclusionRule.ListItems(lstInclusionRule.ListItems.count).subItems(2) = RECSET(0)("Description")
            lstInclusionRule.ListItems(lstInclusionRule.ListItems.count).subItems(3) = RECSET(0)("SupplierTypeId")
            lstInclusionRule.ListItems(lstInclusionRule.ListItems.count).subItems(4) = RECSET(0)("RoomTypeId")
            lstInclusionRule.ListItems(lstInclusionRule.ListItems.count).subItems(5) = RECSET(0)("PackageId")
            lstInclusionRule.ListItems(lstInclusionRule.ListItems.count).subItems(6) = RECSET(0)("Excl_PackageId")
            lstInclusionRule.ListItems(lstInclusionRule.ListItems.count).subItems(7) = RECSET(0)("ContractId")
            lstInclusionRule.ListItems(lstInclusionRule.ListItems.count).subItems(8) = RECSET(0)("Excl_ContractId")
            lstInclusionRule.ListItems(lstInclusionRule.ListItems.count).subItems(9) = RECSET(0)("PromotionId")
            lstInclusionRule.ListItems(lstInclusionRule.ListItems.count).subItems(10) = RECSET(0)("Excl_PromotionId")
            lstInclusionRule.ListItems(lstInclusionRule.ListItems.count).subItems(11) = RECSET(0)("Status")
            RECSET(0).MoveNext
        Loop
    End If
    
    If CurrIdx > 0 And CurrIdx <= lstInclusionRule.ListItems.count Then
        lstInclusionRule.SelectedItem = lstInclusionRule.ListItems(CurrIdx)
    End If
    
End Sub

Private Sub BuildSortOrderSQL(txtSQL$)

    If lstInclusionRule.SortKey > 0 Then
        txtSQL$ = txtSQL$ & " ORDER BY"
        Select Case lstInclusionRule.SortKey
        Case 1:
            txtSQL$ = txtSQL$ & " Id"
        Case 2:
            txtSQL$ = txtSQL$ & " Description"
        Case 3:
            txtSQL$ = txtSQL$ & " SupplierTypeId"
        Case 4:
            txtSQL$ = txtSQL$ & " RoomTypeId"
        Case 5:
            txtSQL$ = txtSQL$ & " PackageId"
        Case 6:
            txtSQL$ = txtSQL$ & " Excl_PackageId"
        Case 7:
            txtSQL$ = txtSQL$ & " ContractId"
        Case 8:
            txtSQL$ = txtSQL$ & " Excl_ContractId"
        Case 9:
            txtSQL$ = txtSQL$ & " PromotionId"
        Case 10:
            txtSQL$ = txtSQL$ & " Excl_PromotionId"
        Case 11:
            txtSQL$ = txtSQL$ & " Status"
        End Select
        If lstInclusionRule.SortOrder = lvwAscending Then
            txtSQL$ = txtSQL$ & " ASC"
        Else
            txtSQL$ = txtSQL$ & " DESC"
        End If
    End If

End Sub
