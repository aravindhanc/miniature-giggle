VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmAdvertise 
   Caption         =   "How Did You Hear About Us"
   ClientHeight    =   10185
   ClientLeft      =   510
   ClientTop       =   1560
   ClientWidth     =   19635
   Icon            =   "FrmAdvertise.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   10185
   ScaleWidth      =   19635
   Begin VB.Frame Frame1 
      Caption         =   "Filter HDYHAUs"
      Height          =   615
      Left            =   4560
      TabIndex        =   6
      Top             =   120
      Width           =   3975
      Begin VB.OptionButton optFilterOpenClosedAll 
         Caption         =   "Pending"
         Height          =   255
         Index           =   3
         Left            =   2040
         TabIndex        =   10
         Top             =   240
         Width           =   975
      End
      Begin VB.OptionButton optFilterOpenClosedAll 
         Caption         =   "All"
         Height          =   255
         Index           =   2
         Left            =   3120
         TabIndex        =   9
         Top             =   240
         Width           =   735
      End
      Begin VB.OptionButton optFilterOpenClosedAll 
         Caption         =   "Closed"
         Height          =   255
         Index           =   1
         Left            =   1080
         TabIndex        =   8
         Top             =   240
         Width           =   855
      End
      Begin VB.OptionButton optFilterOpenClosedAll 
         Caption         =   "Open"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   7
         Top             =   240
         Value           =   -1  'True
         Width           =   975
      End
   End
   Begin VB.ComboBox ComboFirstTier 
      Height          =   315
      ItemData        =   "FrmAdvertise.frx":030A
      Left            =   1080
      List            =   "FrmAdvertise.frx":030C
      TabIndex        =   5
      Top             =   340
      Width           =   3255
   End
   Begin MSFlexGridLib.MSFlexGrid grdAdv 
      Height          =   8775
      Left            =   120
      TabIndex        =   0
      Top             =   1320
      Width           =   19455
      _ExtentX        =   34316
      _ExtentY        =   15478
      _Version        =   393216
      SelectionMode   =   1
      AllowUserResizing=   1
   End
   Begin VB.CommandButton btnClose 
      Caption         =   "Close"
      Height          =   375
      Left            =   18360
      TabIndex        =   2
      Top             =   600
      Width           =   1095
   End
   Begin VB.CommandButton btnSel 
      Caption         =   "Add..."
      Height          =   375
      Index           =   0
      Left            =   18360
      TabIndex        =   1
      Top             =   120
      Width           =   1095
   End
   Begin VB.Label LabelFirstTier 
      Caption         =   "Tier 1:"
      Height          =   255
      Left            =   240
      TabIndex        =   4
      Top             =   400
      Width           =   855
   End
   Begin VB.Label lbl 
      Caption         =   "How Did You Hear About Us categories"
      Height          =   255
      Index           =   2
      Left            =   240
      TabIndex        =   3
      Top             =   960
      Width           =   3255
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000005&
      X1              =   0
      X2              =   12840
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Menu mnu 
      Caption         =   "File"
      Index           =   0
      Begin VB.Menu fleAdd 
         Caption         =   "&Add"
         Index           =   0
         Shortcut        =   ^A
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Print"
         Index           =   0
         Shortcut        =   ^P
      End
      Begin VB.Menu fleExit 
         Caption         =   "&Exit"
         Index           =   0
         Shortcut        =   ^X
      End
   End
   Begin VB.Menu fleSort 
      Caption         =   "Sort"
      Index           =   0
      Begin VB.Menu fleByDescription 
         Caption         =   "By Description"
         Index           =   0
      End
      Begin VB.Menu fleByStartDate 
         Caption         =   "By Start Date"
         Index           =   0
      End
      Begin VB.Menu fleByEndDate 
         Caption         =   "By End Date"
         Index           =   0
      End
      Begin VB.Menu mnuSortByCustomerMarket 
         Caption         =   "By Customer Market"
      End
      Begin VB.Menu mnuSortByBrand 
         Caption         =   "By Brand"
      End
   End
End
Attribute VB_Name = "frmAdvertise"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim clp$
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean
Dim selectedFirstTier   As Integer
Dim m_SortColumn        As Integer
Dim m_SortOrder         As Integer


' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Public iComboFirstTierIndex    As Integer


Private Sub btnClose_Click()
    Unload Me
End Sub
Private Sub btnsel_Click(Index As Integer)
    Call optmnu_Click(Index)
End Sub

Private Sub cmbCustomerMarket_Click()
    'reload grid
    'ERROR:  CS 20130527 : grdAdv_Click does not exist!
    'Call grdAdv_Click
End Sub


Public Sub ComboFirstTier_Click()
    
    Dim ComboFirstTierSelection As Integer
    
    ComboFirstTierSelection = ComboFirstTier.ItemData(ComboFirstTier.ListIndex)

    '*** Call Populate Advertisement Grid method, pass in ComboFirstTierSelection
    Call LoadAdvertisementGrid(ComboFirstTierSelection)
    gFirstTierIndex = ComboFirstTier.ListIndex - 1
    'gFirstTierIndex = ComboFirstTierSelection

End Sub


Private Sub fleAdd_Click(Index As Integer)
    
    Call optmnu_Click(0)
    
End Sub

Private Sub fleByDescription_Click(Index As Integer)
    
    Call SortByColumn(4)
    
End Sub

Private Sub fleByEndDate_Click(Index As Integer)
    
    Call SortByColumn(6)


End Sub

Private Sub fleByStartDate_Click(Index As Integer)
    
    Call SortByColumn(5)

End Sub

Private Sub fleExit_Click(Index As Integer)
    
    Unload Me
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub


Private Sub grdAdv_DblClick()
Dim txtSQL$
Dim i As Integer
Dim x As Integer
Dim brand_split() As String

    If grdAdv.MouseRow = 0 Then Exit Sub

    gFirstTierIndex = ComboFirstTier.ListIndex - 1
    LoadVBForm frmAddAdv

    '=== set which brands are selected
    If (Len(grdAdv.TextMatrix(grdAdv.rowsel, 7)) > 0) Then
        frmAddAdv.lstBrand.Selected(0) = False
        brand_split = Split(grdAdv.TextMatrix(grdAdv.rowsel, 7), ",")
        For x = 0 To UBound(brand_split)
            For i = 1 To frmAddAdv.lstBrand.ListCount - 1
                If frmAddAdv.lstBrand.ItemData(i) = CInt(brand_split(x)) Then
                    frmAddAdv.lstBrand.Selected(i) = True
                    Exit For
                End If
            Next i
        Next x
    End If

    '=== pass values into fields into the ad advert form
    
    '== parent advert id
    frmAddAdv.txtFirstTierId.Text = grdAdv.TextMatrix(grdAdv.rowsel, 1)
    '== advert text
    frmAddAdv.txtAdvertisement.Text = grdAdv.TextMatrix(grdAdv.rowsel, 4)
    '== advert id
    frmAddAdv.txtAdvId.Text = grdAdv.TextMatrix(grdAdv.rowsel, 3)
    '== start date
    frmAddAdv.TxtStartDate.Text = grdAdv.TextMatrix(grdAdv.rowsel, 5)
    '== end date
    frmAddAdv.TxtEndDate.Text = grdAdv.TextMatrix(grdAdv.rowsel, 6)
    
    gCHANGE = False
    gMODIFY = True
    
    frmAddAdv.Show vbModal  'modal
    
    DoEvents
    ComboFirstTier.ListIndex = (gFirstTierIndex + 1) '*** to cater for the ALL item
    ComboFirstTier_Click
    DoEvents


End Sub

Private Sub optmnu_Click(Index As Integer)
Dim i As Integer
Dim x As Integer
Dim txtSQL$
Dim brand_split() As String

    gFirstTierIndex = ComboFirstTier.ListIndex - 1
    
    Select Case Index
    Case 0:   'add row
        grdAdv.row = grdAdv.rowsel
        grdAdv.col = 1
        gMODIFY = False
        LoadVBForm frmAddAdv

        frmAddAdv.txtFirstTierId.Text = grdAdv.Text
        frmAddAdv.txtAdvId.Text = ""
        gCHANGE = False
        frmAddAdv.Show vbModal  'modal
        
    Case 2:   'gMODIFY row
        grdAdv.row = grdAdv.rowsel
        grdAdv.col = 1
        gMODIFY = True
        LoadVBForm frmAddAdv
        frmAddAdv.txtFirstTierId.Text = grdAdv.Text
        frmAddAdv.Show vbModal  'modal
    
    End Select
    
    'reload grid
    'Call Form_Load
    
    DoEvents
    ComboFirstTier.ListIndex = (gFirstTierIndex + 1) '*** to cater for the ALL item
    ComboFirstTier_Click
    DoEvents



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
ReDim sort(0)
ReDim subfrmTxt(0)
ReDim param(0)

Select Case Index
Case 0: 'print
    rptTitle = "How Did You Hear About Us Report"
    rptName = gRPTDIR & "advertisement.rpt"
    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
End Select

End Sub

Private Sub Form_Activate()

    On Error Resume Next
    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If
    
    Me.btnSel(0).enabled = prvModify
    Me.btnSel(2).enabled = prvModify

End Sub

Public Sub Form_Load()
Dim i As Integer
Dim txtSQL$

    'Set column widths (first tier)
    grdAdv.Cols = 12
    grdAdv.ColWidth(0) = 100        'nothing
    grdAdv.ColWidth(1) = 0          'parent_id
    grdAdv.ColWidth(2) = 1500       'parent description
    grdAdv.ColWidth(3) = 500        'Advertisement_id
    grdAdv.ColWidth(4) = 5000       'Description
    grdAdv.ColWidth(5) = 1100       'Start_date
    grdAdv.ColWidth(6) = 1100       'End_date
    grdAdv.ColWidth(7) = 0          'brandids
    grdAdv.ColWidth(8) = 4000       'customermarket
    grdAdv.ColWidth(9) = 16000      'brand
    grdAdv.ColWidth(10) = 0         'StartDate formatted YYYYMMDD for Sorting
    grdAdv.ColWidth(11) = 0         'EndDate formatted YYYYMMDD for Sorting
  
    
    'Load company combo box
    txtSQL$ = "SELECT 0 as advertisement_id, '[All]' as description UNION " & _
    "SELECT advertisement.advertisement_id, description " & _
    "FROM dbo.advertisement " & _
    "WHERE parent_advertisement_id =0 " & _
    "ORDER BY description"
    
    Call LoadBox(ComboFirstTier, txtSQL$, 0)
    
    '===Load How Did You Hear About Us List
    Call LoadAdvertisementGrid(0)
    
    Call InitForm(Me)
    
End Sub

Private Sub LoadAdvertisementGrid(ComboFirstTierListIndex As Integer)

    Dim txtSQL$

    '*******************************************************************************************************************************************************************
    '*** Compose SQL Statement for How Did You Hear About Us List to populate grdAdv.
    '*** Use [FOR XML PATH] clause to concatenate rows and create comma delimited fields for customer_market and brand
    '*** USE [STUFF] function to replace the first comma in the field with blank string (ie gets rid of the first comma in the field)
    
    '*** Select from Derived Table [t1]
    txtSQL$ = "SELECT   1, " & _
              "         parent_advertisement_id, " & _
              "         description, " & _
              "         advertisement_id, " & _
              "         desc2, " & _
              "         start_date, " & _
              "         end_date, " & _
              "         brand_id, " & _
              "         IsNull(customer_market,'All') as customer_market, " & _
              "         brand = " & _
              "               case " & _
              "                     when brand = '' then 'All' " & _
              "                     Else Replace(brand, '&amp;', '&') " & _
              "               End, " & _
              "         StartDateFormattedForSort, " & _
              "         EndDateFormattedForSort " & _
            "FROM " & _
            "("
    
    txtSQL$ = txtSQL$ & "SELECT " & _
                        " a.parent_advertisement_id, " & _
                        " a2.description, " & _
                        " a.advertisement_id, " & _
                        " a.description as desc2, " & _
                        " a.start_date, " & _
                        " a.end_date, " & _
                        " CONVERT(varchar(8), a.start_date, 112) as StartDateFormattedForSort, " & _
                        " CONVERT(varchar(8), a.end_date, 112) as EndDateFormattedForSort, " & _
                        " a.brand_id, "
    '*** Add customer_market field
    txtSQL$ = txtSQL$ & "customer_market = " & _
                        "STUFF((SELECT      CAST(', ' + description AS VARCHAR(MAX)) " & _
                        "       FROM        lookup l " & _
                        "       JOIN        advertisement_customerMarket acm ON acm.advertisement_id = a.advertisement_id " & _
                        "       WHERE       l.type ='CUSTOMER MARKET' " & _
                        "       AND         l.id = acm.customer_market_id " & _
                        "       ORDER BY    CAST(', ' + description AS VARCHAR(MAX)) FOR XML PATH ('')), 1, 1, '' ), "
    '*** Add brand field
    txtSQL$ = txtSQL$ & "brand = " & _
                        "STUFF((SELECT      CAST(', ' + description AS VARCHAR(MAX)) " & _
                        "       FROM        lookup l " & _
                        "       WHERE       l.type ='BRAND TYPE' " & _
                        "       AND         l.id in (select value from udf_split(a.brand_id,',')) " & _
                        "       ORDER BY    CAST(', ' + description AS VARCHAR(MAX)) FOR XML PATH ('')), 1, 1, '' ) "
                        
    txtSQL$ = txtSQL$ & "FROM dbo.advertisement a(nolock) " & _
                        "INNER JOIN dbo.advertisement a2(nolock) ON a.parent_advertisement_id = a2.advertisement_id " & _
                        "WHERE a.parent_advertisement_id <> 0 "
    
    '=== if a value is selected for which advert to show then add this condition
    If (ComboFirstTierListIndex <> "0") Then
        txtSQL$ = txtSQL$ & " AND a.parent_advertisement_id = " & ComboFirstTierListIndex
    End If
    
    '*** Filter on Open, Closed or All settings (radio buttons on frmAdvertise)
    If optFilterOpenClosedAll(0).Value Then '*** Show Open HDYHAUs
        txtSQL$ = txtSQL$ & " AND getdate() between a.start_date and a.end_date "
    ElseIf optFilterOpenClosedAll(1).Value Then '*** Show Closed HDYHAUs
        txtSQL$ = txtSQL$ & " AND getdate() >= a.end_date "
    ElseIf optFilterOpenClosedAll(3).Value Then '*** Show Pending HDYHAUs
        txtSQL$ = txtSQL$ & " AND a.start_date > getdate() "
    Else
        'All must be selected, so don't apply any filter
    End If
    txtSQL$ = txtSQL$ & ") AS t1 " '***Close derived table [t1]
   
    txtSQL$ = txtSQL$ & " ORDER BY description, desc2"
    
    '*** End of SQL Statement
    '*******************************************************************************************************************************************************************
    
    Call CLEARGrid(grdAdv, "parentId" & vbTab & "Tier 1" & vbTab & "Id" & vbTab & "Tier 2 Description" & vbTab & "Start Date" & vbTab & "End Date" & vbTab & "brand_id" & vbTab & "Customer Markets" & vbTab & "Brands" & vbTab & "SortStartDate" & vbTab & "SortEndDate")
    Call LoadGrid(grdAdv, txtSQL$, "parentId" & vbTab & "Tier 1" & vbTab & "Id" & vbTab & "Tier 2 Description" & vbTab & "Start Date" & vbTab & "End Date" & vbTab & "brand_id" & vbTab & "Customer Markets" & vbTab & "Brands" & vbTab & "SortStartDate" & vbTab & "SortEndDate")

    'display first row
    grdAdv.TopRow = 1

    'make first data cell the active cell
    grdAdv.row = 1
    grdAdv.col = 1

End Sub

Private Sub grdAdv_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)

   ' If this is not row 0, do nothing.
    If grdAdv.MouseRow <> 0 Then Exit Sub

    ' Sort by the clicked column.
    SortByColumn grdAdv.MouseCol
        
End Sub

Private Sub mnuSortByBrand_Click()
    
    Call SortByColumn(9)

End Sub

Private Sub mnuSortByCustomerMarket_Click()
    
    Call SortByColumn(8)

End Sub

Private Sub optFilterOpenClosedAll_Click(Index As Integer)
    
    Dim ComboFirstTierSelection As Integer
    
    ComboFirstTierSelection = ComboFirstTier.ItemData(ComboFirstTier.ListIndex)

    '*** Call Populate Advertisement Grid method, pass in ComboFirstTierSelection
    Call LoadAdvertisementGrid(ComboFirstTierSelection)
    
End Sub

Private Sub SortByColumn(ByVal sort_column As Integer)
    
    'Reset the sort column to the SortedDate column (YYYYMMDD)
    Select Case sort_column
        Case 5 'Start Date
            sort_column = 10
        Case 6 'End Date
            sort_column = 11
    End Select

    ' Hide the FlexGrid.
    grdAdv.Visible = False
    grdAdv.Refresh

    ' Sort using the clicked column.
    grdAdv.col = sort_column
    grdAdv.ColSel = sort_column
    grdAdv.row = 0
    grdAdv.rowsel = 0
    
    ' If this is a new sort column, sort ascending.
    ' Otherwise switch which sort order we use.
    If m_SortColumn <> sort_column Then
        m_SortOrder = flexSortGenericAscending
    ElseIf m_SortOrder = flexSortGenericAscending Then
        m_SortOrder = flexSortGenericDescending
    Else
        m_SortOrder = flexSortGenericAscending
    End If
    grdAdv.sort = m_SortOrder

    m_SortColumn = sort_column
    
    grdAdv.Visible = True
End Sub

