VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form frmQantasLoyaltyMaintenance 
   Caption         =   "Qantas Loyalty Calculation Rules Maintenance"
   ClientHeight    =   9600
   ClientLeft      =   225
   ClientTop       =   855
   ClientWidth     =   13965
   LinkTopic       =   "Form1"
   ScaleHeight     =   9600
   ScaleWidth      =   13965
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnSaveAs 
      Caption         =   "Save As ..."
      Height          =   375
      Left            =   11400
      TabIndex        =   9
      Top             =   240
      Width           =   1095
   End
   Begin VB.CommandButton btnModify 
      Caption         =   "Modify ..."
      Height          =   375
      Left            =   10200
      TabIndex        =   8
      Top             =   240
      Width           =   1095
   End
   Begin VB.CommandButton btnClose 
      Caption         =   "Close"
      Height          =   375
      Left            =   12600
      TabIndex        =   7
      Top             =   240
      Width           =   1095
   End
   Begin VB.CommandButton btnAdd 
      Caption         =   "Add ..."
      Height          =   375
      Left            =   7800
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
      Left            =   9000
      TabIndex        =   1
      Top             =   240
      Width           =   1095
   End
   Begin MSComctlLib.ListView lstCalculationRule 
      Height          =   8415
      Left            =   240
      TabIndex        =   0
      Top             =   840
      Width           =   13455
      _ExtentX        =   23733
      _ExtentY        =   14843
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
      Left            =   360
      TabIndex        =   10
      Top             =   6000
      Width           =   13215
      _ExtentX        =   23310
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
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Save As"
         Index           =   4
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Item Inclusions"
      Index           =   2
   End
   Begin VB.Menu mnu 
      Caption         =   "&Reports"
      Index           =   3
      Begin VB.Menu rptmnu 
         Caption         =   "&Export Calculation Rules"
         Index           =   0
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Export Inclusion Rules"
         Index           =   1
         Visible         =   0   'False
      End
   End
End
Attribute VB_Name = "frmQantasLoyaltyMaintenance"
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
Dim prvDelete_local     As Boolean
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

Private Sub btnSaveAs_Click()

    If prvModify Then Call optmnu_Click(4)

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
    
    optmnu(0).enabled = prvModify
    optmnu(1).enabled = (prvDelete And prvDelete_local)
    optmnu(2).enabled = prvModify
    optmnu(4).enabled = prvModify
    btnAdd.enabled = prvModify
    btnDelete.enabled = (prvDelete And prvDelete_local)
    btnModify.enabled = prvModify
    btnSaveAs.enabled = prvModify
    
End Sub

Private Sub Form_Load()

    lstCalculationRule.Sorted = False
    lstCalculationRule.SortKey = 0

    lstCalculationRule.ColumnHeaders.Add , , "", 0
    lstCalculationRule.ColumnHeaders.Add , , "ID", 500
    lstCalculationRule.ColumnHeaders.Add , , "Description", 4000
    lstCalculationRule.ColumnHeaders.Add , , "Matrix Action", 1500
    lstCalculationRule.ColumnHeaders.Add , , "Matrix Rate", 1500
    lstCalculationRule.ColumnHeaders.Add , , "Matrix Bonus", 1500
    lstCalculationRule.ColumnHeaders.Add , , "Brand", 1500
    lstCalculationRule.ColumnHeaders.Add , , "Currency", 1500
    lstCalculationRule.ColumnHeaders.Add , , "Promotion", 1500
    lstCalculationRule.ColumnHeaders.Add , , "Tour Min Days", 1500
    lstCalculationRule.ColumnHeaders.Add , , "Book Date From", 1500
    lstCalculationRule.ColumnHeaders.Add , , "Book Date To", 1500
    lstCalculationRule.ColumnHeaders.Add , , "Dept Date From", 1500
    lstCalculationRule.ColumnHeaders.Add , , "Dept Date To", 1500
    lstCalculationRule.ColumnHeaders.Add , , "Status", 1500
    CurrIdx = 0
    
    Call loadCalculationRules
    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub lstCalculationRule_BeforeLabelEdit(Cancel As Integer)

    Cancel = True
    
End Sub

Private Sub lstCalculationRule_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)

    lstCalculationRule.SortKey = ColumnHeader.SubItemIndex
    If lstCalculationRule.SortOrder = lvwAscending Then
        lstCalculationRule.SortOrder = lvwDescending
    Else
        lstCalculationRule.SortOrder = lvwAscending
    End If
    Call loadCalculationRules
        
End Sub
Private Sub lstCalculationRule_DblClick()

    If prvModify Then Call optmnu_Click(2)
    
End Sub

Private Sub lstCalculationRule_ItemClick(ByVal item As MSComctlLib.ListItem)

    prvDelete_local = True
    If Not item Is Nothing Then
        If gSecureCode <> "ISYS" And dateTime.Date >= CDate(item.ListSubItems(9)) Then
            prvDelete_local = False
        End If
    End If
    optmnu(1).enabled = prvDelete_local
    btnDelete.enabled = prvDelete_local

End Sub

Private Sub lstCalculationRule_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)

    If Button = vbRightButton Then
        PopupMenu mnu(1)
    End If
    
End Sub

Private Sub mnu_Click(Index As Integer)
Dim txtSQL$
Dim iB As Integer
    
    Select Case Index
    Case 0:     'File
    Case 1:     'Option
    Case 2:     'Item Inclusions
        
        LoadVBForm frmQantasLoyaltyItemInclusion
        frmQantasLoyaltyItemInclusion.Tag = Me.Tag
        frmQantasLoyaltyItemInclusion.Show vbModal
        
    End Select

End Sub

Private Sub optFilterOpenClosedAll_Click(Index As Integer)

    Call loadCalculationRules
    
End Sub

Private Sub optmnu_Click(Index As Integer)
Dim txtSQL$
Dim iB As Integer
Dim cib As New clsInputBox

    CurrIdx = 0
    
    Select Case Index
    Case 0:     'Add
        gMODIFY = True
        gCHANGE = False
        
        LoadVBForm frmQantasLoyaltyModify
        frmQantasLoyaltyModify.Tag = Me.Tag
        frmQantasLoyaltyModify.SelectedID = "0"
        frmQantasLoyaltyModify.Caption = frmQantasLoyaltyModify.Caption & " - New"
        frmQantasLoyaltyModify.Show vbModal
    Case 1:     'Delete
        If lstCalculationRule.SelectedItem Is Nothing Then Exit Sub
        
        gCHANGE = False
        gMODIFY = True
                    
        If MsgBox("Are you sure you want to delete Calculation Rule #" & Trim(lstCalculationRule.ListItems(lstCalculationRule.SelectedItem.Index).subItems(1)) & "?", vbYesNo, "Delete") = vbNo Then Exit Sub
        txtSQL$ = "DELETE FROM QFF_PointsCalculationMatrix WHERE ID = " & Trim(lstCalculationRule.ListItems(lstCalculationRule.SelectedItem.Index).subItems(1))
        
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            iB = MsgBox("Record could not be deleted", vbCritical, GetAppTitle)
        Else
            gCHANGE = True
        End If
    Case 2:     'Modify
        If lstCalculationRule.SelectedItem Is Nothing Then Exit Sub
        
        gMODIFY = True
        gCHANGE = False
        
        CurrIdx = lstCalculationRule.SelectedItem.Index
        frmQantasLoyaltyModify.Tag = Me.Tag
        frmQantasLoyaltyModify.SelectedID = lstCalculationRule.ListItems(lstCalculationRule.SelectedItem.Index).subItems(1)
        frmQantasLoyaltyModify.Caption = frmQantasLoyaltyModify.Caption & " - #" & lstCalculationRule.ListItems(lstCalculationRule.SelectedItem.Index).subItems(1)
        LoadVBForm frmQantasLoyaltyModify
        frmQantasLoyaltyModify.Show vbModal
    Case 4:
        Dim save_description As String
        Dim m As VbMsgBoxResult
        
        With cib
            .BoxCaption = "Save As"
            .BoxPromptText = "Please enter the Description for this Calculation Rule."
            .BoxDataType = ibxText
            .InputBoxValue "", save_description, m
        End With
        
        If m = vbCancel Then Exit Sub
        If Len(save_description) > 0 Then
            gDB.BeginTrans

            If gSecureCode <> "ISYS" And lstCalculationRule.ListItems(lstCalculationRule.SelectedItem.Index).subItems(13) = "Closed" Then
                txtSQL$ = "INSERT INTO dbo.QFF_PointsCalculationMatrix (description, MatrixAction, MatrixRate, MatrixType, MatrixBonus, BookStartDate, BookEndDate, DepartureStartDate, " & _
                          "DepartureEndDate, TourMinDays, Currency, OfficeId, DepartmentId, CustomerId, CustomerType, CustomerMarketId, AgencyChainCode, AgencyCode, AgencySubCode, " & _
                          "PackageId, BrandId, TourMarketId, PackageType, TourClassificationId, CruiseType, PromotionId, IsActive, Excl_PromotionCategory, Excl_PromotionCategoryType) " & _
                          " SELECT '" & FixQuote(Trim(save_description)) & "', MatrixAction, MatrixRate, MatrixType, MatrixBonus, '1/1/2050' BookStartDate, '31/12/2050' BookEndDate, DepartureStartDate, " & _
                          "'31/12/2050' DepartureEndDate, TourMinDays, Currency, OfficeId, DepartmentId, CustomerId, CustomerType, CustomerMarketId, AgencyChainCode, AgencyCode, AgencySubCode, " & _
                          "PackageId, BrandId, TourMarketId, PackageType, TourClassificationId, CruiseType, PromotionId, 1, Excl_PromotionCategory, Excl_PromotionCategoryType " & _
                          "FROM dbo.QFF_PointsCalculationMatrix WHERE Id = " & Val(lstCalculationRule.ListItems(lstCalculationRule.SelectedItem.Index).subItems(1))
            Else
                txtSQL$ = "INSERT INTO dbo.QFF_PointsCalculationMatrix (description, MatrixAction, MatrixRate, MatrixType, MatrixBonus, BookStartDate, BookEndDate, DepartureStartDate, " & _
                          "DepartureEndDate, TourMinDays, Currency, OfficeId, DepartmentId, CustomerId, CustomerType, CustomerMarketId, AgencyChainCode, AgencyCode, AgencySubCode, " & _
                          "PackageId, BrandId, TourMarketId, PackageType, TourClassificationId, CruiseType, PromotionId, IsActive, Excl_PromotionCategory, Excl_PromotionCategoryType) " & _
                          " SELECT '" & FixQuote(Trim(save_description)) & "', MatrixAction, MatrixRate, MatrixType, MatrixBonus, BookStartDate, BookEndDate, DepartureStartDate, " & _
                          "DepartureEndDate, TourMinDays, Currency, OfficeId, DepartmentId, CustomerId, CustomerType, CustomerMarketId, AgencyChainCode, AgencyCode, AgencySubCode, " & _
                          "PackageId, BrandId, TourMarketId, PackageType, TourClassificationId, CruiseType, PromotionId, 1, Excl_PromotionCategory, Excl_PromotionCategoryType " & _
                          "FROM dbo.QFF_PointsCalculationMatrix WHERE Id = " & Val(lstCalculationRule.ListItems(lstCalculationRule.SelectedItem.Index).subItems(1))
            End If
            If ATTEMPT(0, TRANSACTION, txtSQL$, True) <= 0 Then
                gDB.RollbackTrans
                MsgBox "There was an error saving the Calculation Rule!", vbCritical, GetAppTitle
                Exit Sub
            End If
            
            gDB.CommitTrans
            MsgBox "Your data has been successfully saved", vbOKOnly, GetAppTitle
            gCHANGE = True
        End If
    End Select
    
    If gCHANGE Then
        Call loadCalculationRules
    End If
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

    txtSQL = "Select Id [RowId], * From vw_QFF_PointsCalculationMatrix"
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

Private Sub loadCalculationRules()
Dim txtSQL$

    lstCalculationRule.ListItems.clear

    txtSQL$ = "SELECT Id, Description, MatrixAction, MatrixRate, MatrixBonus, BrandId, Currency, Promotion, "
    txtSQL$ = txtSQL$ & " TourMinDays, BookStartDate, BookEndDate, DepartureStartDate, DepartureEndDate, Status "
    txtSQL$ = txtSQL$ & " FROM vw_QFF_PointsCalculationMatrix "
    If optFilterOpenClosedAll(0).Value Then '*** Show Open
        txtSQL$ = txtSQL$ & " WHERE Status = 'Open'"
    ElseIf optFilterOpenClosedAll(1).Value Then '*** Show Closed
        txtSQL$ = txtSQL$ & " WHERE Status = 'Closed'"
    End If
    Call BuildSortOrderSQL(txtSQL$)
    
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        Do Until RECSET(0).EOF
            lstCalculationRule.ListItems.Add
            lstCalculationRule.ListItems(lstCalculationRule.ListItems.count).subItems(1) = RECSET(0)("Id")
            lstCalculationRule.ListItems(lstCalculationRule.ListItems.count).subItems(2) = RECSET(0)("Description")
            lstCalculationRule.ListItems(lstCalculationRule.ListItems.count).subItems(3) = RECSET(0)("MatrixAction")
            lstCalculationRule.ListItems(lstCalculationRule.ListItems.count).subItems(4) = RECSET(0)("MatrixRate")
            lstCalculationRule.ListItems(lstCalculationRule.ListItems.count).subItems(5) = RECSET(0)("MatrixBonus")
            lstCalculationRule.ListItems(lstCalculationRule.ListItems.count).subItems(6) = RECSET(0)("BrandId")
            lstCalculationRule.ListItems(lstCalculationRule.ListItems.count).subItems(7) = RECSET(0)("Currency")
            lstCalculationRule.ListItems(lstCalculationRule.ListItems.count).subItems(8) = RECSET(0)("Promotion")
            lstCalculationRule.ListItems(lstCalculationRule.ListItems.count).subItems(9) = RECSET(0)("TourMinDays")
            lstCalculationRule.ListItems(lstCalculationRule.ListItems.count).subItems(10) = RECSET(0)("BookStartDate")
            lstCalculationRule.ListItems(lstCalculationRule.ListItems.count).subItems(11) = RECSET(0)("BookEndDate")
            lstCalculationRule.ListItems(lstCalculationRule.ListItems.count).subItems(12) = RECSET(0)("DepartureStartDate")
            lstCalculationRule.ListItems(lstCalculationRule.ListItems.count).subItems(13) = RECSET(0)("DepartureEndDate")
            lstCalculationRule.ListItems(lstCalculationRule.ListItems.count).subItems(14) = RECSET(0)("Status")
            RECSET(0).MoveNext
        Loop
    End If
    
    If CurrIdx > 0 And CurrIdx <= lstCalculationRule.ListItems.count Then
        lstCalculationRule.SelectedItem = lstCalculationRule.ListItems(CurrIdx)
    End If
    
    Call lstCalculationRule_ItemClick(lstCalculationRule.SelectedItem)
    
End Sub

Private Sub BuildSortOrderSQL(txtSQL$)

    If lstCalculationRule.SortKey > 0 Then
        txtSQL$ = txtSQL$ & " ORDER BY"
        Select Case lstCalculationRule.SortKey
        Case 1:
            txtSQL$ = txtSQL$ & " Id"
        Case 2:
            txtSQL$ = txtSQL$ & " Description"
        Case 3:
            txtSQL$ = txtSQL$ & " MatrixAction"
        Case 4:
            txtSQL$ = txtSQL$ & " MatrixRate"
        Case 5:
            txtSQL$ = txtSQL$ & " MatrixBonus"
        Case 6:
            txtSQL$ = txtSQL$ & " BrandId"
        Case 7:
            txtSQL$ = txtSQL$ & " Currency"
        Case 8:
            txtSQL$ = txtSQL$ & " Promotion"
        Case 9:
            txtSQL$ = txtSQL$ & " TourMinDays"
        Case 10:
            txtSQL$ = txtSQL$ & " BookStartDate"
        Case 11:
            txtSQL$ = txtSQL$ & " BookEndDate"
        Case 12:
            txtSQL$ = txtSQL$ & " DepartureStartDate"
        Case 13:
            txtSQL$ = txtSQL$ & " DepartureEndDate"
        Case 14:
            txtSQL$ = txtSQL$ & " Status"
        End Select
        If lstCalculationRule.SortOrder = lvwAscending Then
            txtSQL$ = txtSQL$ & " ASC"
        Else
            txtSQL$ = txtSQL$ & " DESC"
        End If
    End If

End Sub


