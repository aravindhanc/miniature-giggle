VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmEDoc 
   Caption         =   "Invoice Attachment"
   ClientHeight    =   9675
   ClientLeft      =   225
   ClientTop       =   555
   ClientWidth     =   15030
   LinkTopic       =   "Form1"
   ScaleHeight     =   9675
   ScaleWidth      =   15030
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnModify 
      Caption         =   "Modify ..."
      Height          =   375
      Left            =   12480
      TabIndex        =   9
      Top             =   480
      Width           =   1095
   End
   Begin VB.CommandButton btnDelete 
      Caption         =   "Delete"
      Height          =   375
      Left            =   11280
      TabIndex        =   8
      Top             =   480
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Caption         =   "Filter Documents"
      Height          =   615
      Left            =   240
      TabIndex        =   3
      Top             =   240
      Width           =   4215
      Begin VB.OptionButton optFilterOpenClosedAll 
         Caption         =   "Closed"
         Height          =   255
         Index           =   1
         Left            =   1080
         TabIndex        =   6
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
      Begin VB.OptionButton optFilterOpenClosedAll 
         Caption         =   "All"
         Height          =   255
         Index           =   2
         Left            =   3120
         TabIndex        =   5
         Top             =   240
         Width           =   735
      End
      Begin VB.OptionButton optFilterOpenClosedAll 
         Caption         =   "Pending"
         Height          =   255
         Index           =   3
         Left            =   2040
         TabIndex        =   4
         Top             =   240
         Width           =   975
      End
   End
   Begin VB.CommandButton btnAdd 
      Caption         =   "Add ..."
      Height          =   375
      Left            =   10080
      TabIndex        =   2
      Top             =   480
      Width           =   1095
   End
   Begin VB.CommandButton btnClose 
      Caption         =   "Close"
      Height          =   375
      Left            =   13680
      TabIndex        =   1
      Top             =   480
      Width           =   1095
   End
   Begin MSFlexGridLib.MSFlexGrid grdDoc 
      Height          =   8520
      Left            =   120
      TabIndex        =   0
      Top             =   1080
      Width           =   14775
      _ExtentX        =   26061
      _ExtentY        =   15028
      _Version        =   393216
      SelectionMode   =   1
      AllowUserResizing=   1
   End
   Begin VB.Line Line3 
      BorderColor     =   &H00E0E0E0&
      X1              =   0
      X2              =   19600
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00FFFFFF&
      X1              =   0
      X2              =   19600
      Y1              =   10
      Y2              =   10
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      X1              =   12600
      X2              =   12615
      Y1              =   0
      Y2              =   15
   End
   Begin VB.Menu mnuFile 
      Caption         =   "&File"
      Begin VB.Menu mnuFileClose 
         Caption         =   "Close"
      End
   End
   Begin VB.Menu mnuOption 
      Caption         =   "&Options"
      Begin VB.Menu mnuOptionAdd 
         Caption         =   "Add ..."
      End
      Begin VB.Menu mnuOptionDelete 
         Caption         =   "Delete"
      End
      Begin VB.Menu mnuOptionModify 
         Caption         =   "Modify ..."
      End
   End
   Begin VB.Menu mnuSort 
      Caption         =   "&Sort"
      Begin VB.Menu mnuSortDocument 
         Caption         =   "Document"
      End
      Begin VB.Menu mnuSortDescription 
         Caption         =   "Description"
      End
      Begin VB.Menu mnuSortStartDate 
         Caption         =   "Package Start Date"
      End
      Begin VB.Menu mnuSortEndDate 
         Caption         =   "Package End Date"
      End
      Begin VB.Menu mnuSortBookingStartDate 
         Caption         =   "Booking Start Date"
      End
      Begin VB.Menu mnuSortBookingEndDate 
         Caption         =   "Booking End Date"
      End
   End
   Begin VB.Menu mnuReport 
      Caption         =   "&Report"
      Begin VB.Menu mnuReportExport 
         Caption         =   "Export to Excel"
      End
   End
End
Attribute VB_Name = "frmEDoc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' dc-mod #1605 2013-06-27 Create Invoice PDF attachments User Interface

Option Explicit

Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean
Dim m_SortColumn        As Integer
Dim m_SortOrder         As Integer
Dim eDocsPath           As String
Public lFormHeight      As Long
Public lFormWidth       As Long

Enum flexgridColumn
    col_header
    col_document_id
    col_document
    col_description
    col_start_date
    col_end_date
    col_booking_start_date
    col_booking_end_date
    col_brand_id
    col_tour_market
    col_pckg_type
    col_tour_classification_id
    col_customer_type
    col_customer_market
    col_booking_office
    col_booking_department
    col_internal
    col_travel_trade
    col_supplier_id
    col_club_id
    col_start_date_sort
    col_end_date_sort
    col_booking_start_date_sort
    col_booking_end_date_sort
End Enum

Private Declare Function DeleteFile Lib "kernel32" Alias "DeleteFileA" (ByVal lpFileName As String) As Long

Private Sub btnAdd_Click()
    
    Call mnuOptionAdd_Click
    
End Sub

Private Sub btnClose_Click()

    Unload Me
    
End Sub

Private Sub btnDelete_Click()

    Call mnuOptionDelete_Click

End Sub


Private Sub btnModify_Click()

    Call mnuOptionModify_Click

End Sub

Private Sub mnuFileClose_Click()

    Unload Me

End Sub

Private Sub mnuOptionAdd_Click()

    gMODIFY = False
    LoadVBForm frmAddEDoc
    frmAddEDoc.Caption = "Add " & frmAddEDoc.Caption
    frmAddEDoc.dtPackageDate(0).Value = day(dateTime.Now) & "/" & Month(dateTime.Now) & "/" & Year(dateTime.Now)
    frmAddEDoc.dtBookingDate(0).Value = "1/1/2010"    'day(dateTime.Now) & "/" & Month(dateTime.Now) & "/" & Year(dateTime.Now)
    frmAddEDoc.dtPackageDate(1).Value = "31/12/2050"  '& (Year(dateTime.Now) + 30)
    frmAddEDoc.dtBookingDate(1).Value = "31/12/2050"  '& (Year(dateTime.Now) + 30)
    frmAddEDoc.Show vbModal
    If gCHANGE Then
        gCHANGE = False
        Call LoadDocumentGrid
    End If
    Unload frmAddEDoc

End Sub

Private Sub mnuOptionDelete_Click()

    Dim intResponse As Integer
    intResponse = MsgBox("Are you sure you want to delete document [#" & grdDoc.RowData(grdDoc.row) & "] '" & grdDoc.TextMatrix(grdDoc.row, flexgridColumn.col_document) & "'?", vbYesNo + vbQuestion, "Delete")
    If intResponse = vbYes Then
        Dim txtSQL$
        Dim fileName
        txtSQL$ = "DELETE FROM eDocs WHERE [document_id] = " & grdDoc.RowData(grdDoc.row)
        fileName = eDocsPath & grdDoc.TextMatrix(grdDoc.row, flexgridColumn.col_document)
        gDB.BeginTrans
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            gDB.RollbackTrans
            Exit Sub
        End If
        DeleteFile fileName
        gDB.CommitTrans
        Call LoadDocumentGrid
    End If
    
End Sub

Private Sub mnuOptionModify_Click()

    gMODIFY = True
    LoadVBForm frmAddEDoc
    frmAddEDoc.Caption = "Modify " & frmAddEDoc.Caption & " [#" & Format(grdDoc.Text) & "]"
    frmAddEDoc.Tag = grdDoc.RowData(grdDoc.row)
    frmAddEDoc.Show vbModal
    If gCHANGE Then
        gCHANGE = False
        Call LoadDocumentGrid
    Else
        Exit Sub
    End If
    gMODIFY = False
    Unload frmAddEDoc

End Sub

Private Sub mnuReportExport_Click()

    Dim xlObject    As Excel.application
    Dim xlWB        As Excel.Workbook
    Set xlObject = New Excel.application
    Set xlWB = xlObject.Workbooks.Add
    
    Clipboard.clear             'Clear the Clipboard
    
    With grdDoc
        .col = 1                'From first column
        .row = 0                'From first Row (header)
        .ColSel = .Cols - 5     'Select all columns
        .rowsel = .Rows - 1     'Select all rows
        Clipboard.SetText .clip 'Send to Clipboard
    End With
    
    With xlObject.ActiveWorkbook.ActiveSheet
        .Range("A1").Select     'Select Cell A1 (will paste from here, to different cells)
        .Paste                  'Paste clipboard contents
    End With
    
    ' This makes Excel visible
    xlObject.Visible = True

End Sub

Private Sub mnuSortDocument_Click()

    Call SortByColumn(flexgridColumn.col_document)

End Sub

Private Sub mnuSortDescription_Click()

    Call SortByColumn(flexgridColumn.col_description)

End Sub

Private Sub mnuSortStartDate_Click()

    Call SortByColumn(flexgridColumn.col_start_date)

End Sub

Private Sub mnuSortEndDate_Click()

    Call SortByColumn(flexgridColumn.col_end_date)

End Sub

Private Sub mnuSortBookingStartDate_Click()

    Call SortByColumn(flexgridColumn.col_booking_start_date)

End Sub

Private Sub mnuSortBookingEndDate_Click()

    Call SortByColumn(flexgridColumn.col_booking_end_date)

End Sub

Private Sub optFilterOpenClosedAll_Click(Index As Integer)

    Call LoadDocumentGrid
    Call SortByColumn(flexgridColumn.col_header)
    
End Sub

Private Sub grdDoc_DblClick()
    
    If grdDoc.RowData(grdDoc.row) > 0 Then
        Call mnuOptionModify_Click
    End If
    
End Sub

Private Sub grdDoc_MouseUp(Button As Integer, Shift As Integer, x As Single, Y As Single)

   ' If this is not row 0, do nothing.
    If grdDoc.MouseRow <> 0 Then Exit Sub

    ' Sort by the clicked column.
    SortByColumn grdDoc.MouseCol
        
End Sub

Private Sub Form_Activate()

    On Error Resume Next
    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If
    
    mnuOptionAdd.enabled = prvModify
    mnuOptionModify.enabled = prvModify
    mnuOptionDelete.enabled = prvDelete
    btnAdd.enabled = prvModify
    btnModify.enabled = prvModify
    btnDelete.enabled = prvDelete

End Sub

Public Sub Form_Load()

    prvRead = True
    prvModify = True
    prvDelete = True
    
    'TODO: Get path from ini file
    eDocsPath = gDBDirEDoc(gDBIdx)

    Dim i As Integer
    Dim txtSQL$

    'Set column widths (first tier)
    grdDoc.Cols = 24
    grdDoc.ColWidth(flexgridColumn.col_header) = 100                                 'nothing
    grdDoc.ColWidth(flexgridColumn.col_document_id) = 500                            'document_id
    grdDoc.ColWidth(flexgridColumn.col_document) = 3500                              'document
    grdDoc.ColWidth(flexgridColumn.col_description) = 3500                           'description
    grdDoc.ColWidth(flexgridColumn.col_start_date) = 1600                            'start_date
    grdDoc.ColWidth(flexgridColumn.col_end_date) = 1600                              'end_date
    grdDoc.ColWidth(flexgridColumn.col_booking_start_date) = 1600                    'booking_start_date
    grdDoc.ColWidth(flexgridColumn.col_booking_end_date) = 1600                      'bookinh_end_date
    grdDoc.ColWidth(flexgridColumn.col_brand_id) = 0
    grdDoc.ColWidth(flexgridColumn.col_tour_market) = 0
    grdDoc.ColWidth(flexgridColumn.col_pckg_type) = 0
    grdDoc.ColWidth(flexgridColumn.col_tour_classification_id) = 0
    grdDoc.ColWidth(flexgridColumn.col_customer_type) = 0
    grdDoc.ColWidth(flexgridColumn.col_customer_market) = 0
    grdDoc.ColWidth(flexgridColumn.col_booking_office) = 0
    grdDoc.ColWidth(flexgridColumn.col_booking_department) = 0
    grdDoc.ColWidth(flexgridColumn.col_internal) = 0
    grdDoc.ColWidth(flexgridColumn.col_travel_trade) = 0
    grdDoc.ColWidth(flexgridColumn.col_supplier_id) = 0
    grdDoc.ColWidth(flexgridColumn.col_club_id) = 0
    grdDoc.ColWidth(flexgridColumn.col_start_date_sort) = 0                          'start_date formatted YYYYMMDD for Sorting
    grdDoc.ColWidth(flexgridColumn.col_end_date_sort) = 0                            'end_date formatted YYYYMMDD for Sorting
    grdDoc.ColWidth(flexgridColumn.col_booking_start_date_sort) = 0                  'booking_start_date formatted YYYYMMDD for Sorting
    grdDoc.ColWidth(flexgridColumn.col_booking_end_date_sort) = 0                    'bookinh_end_date formatted YYYYMMDD for Sorting
      
    'Load gridview data
    Call LoadDocumentGrid
    
    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    'Call ResizeMe(Me)
    
End Sub

Private Sub LoadDocumentGrid()

    Dim txtSQL$
    Dim txtGridCol$
    
    '*******************************************************************************************************************************************************************
    '*** Compose SQL Statement for invoice attachment
    
    txtSQL$ = "SELECT       document_id as [ID], " & _
                "           document_id, " & _
                "           [document], " & _
                "           [description], " & _
                "           booking_start_date, " & _
                "           booking_end_date, " & _
                "           start_date, " & _
                "           end_date, " & _
                "           brand_id, " & _
                "           tour_market_id, " & _
                "           pckg_type, " & _
                "           tour_classification_id, " & _
                "           customer_type, " & _
                "           customer_market, " & _
                "           booking_office, " & _
                "           booking_department, " & _
                "           internal, " & _
                "           travel_trade, " & _
                "           supplier_id, " & _
                "           club_id, " & _
                "           CONVERT(varchar(8), a.start_date, 112) as StartDateFormattedForSort, " & _
                "           CONVERT(varchar(8), a.end_date, 112) as EndDateFormattedForSort, " & _
                "           CONVERT(varchar(8), a.booking_start_date, 112) as StartDateFormattedForSort, " & _
                "           CONVERT(varchar(8), a.booking_end_date, 112) as EndDateFormattedForSort " & _
                "FROM eDocs a "

    '*** Filter on Open, Closed or All settings
    If optFilterOpenClosedAll(0).Value Then '*** Show Open
        txtSQL$ = txtSQL$ & " WHERE (getdate() between a.start_date and a.end_date) AND (getdate() between a.booking_start_date and a.booking_end_date) "
    ElseIf optFilterOpenClosedAll(1).Value Then '*** Show Closed
        txtSQL$ = txtSQL$ & " WHERE (getdate() >= a.end_date) OR (getdate() >= a.booking_end_date) "
    ElseIf optFilterOpenClosedAll(3).Value Then '*** Show Pending
        txtSQL$ = txtSQL$ & " WHERE (a.start_date > getdate()) OR (a.booking_start_date > getdate()) "
    Else
        'All must be selected, so don't apply any filter
    End If
    txtSQL$ = txtSQL$ & " ORDER BY document_id"
    
    '*** End of SQL Statement
    '*******************************************************************************************************************************************************************
    
    txtGridCol$ = "Id" & vbTab & _
                  "Document" & vbTab & _
                  "Description" & vbTab & _
                  "Booking Start Date" & vbTab & _
                  "Booking End Date" & vbTab & _
                  "Departure Start Date" & vbTab & _
                  "Departure End Date" & vbTab & _
                  "Brand" & vbTab & _
                  "Tour Market" & vbTab & _
                  "Package Type" & vbTab & _
                  "Tour Classification" & vbTab & _
                  "Customer Type" & vbTab & _
                  "Customer Market" & vbTab & _
                  "Office" & vbTab & _
                  "Department" & vbTab & _
                  "Internal" & vbTab & _
                  "Travel Trade" & vbTab & _
                  "Supplier" & vbTab & _
                  "Club#"

    Call CLEARGrid(grdDoc, txtGridCol$)
    Call LoadGrid(grdDoc, txtSQL$, txtGridCol$)

    'display first row
    grdDoc.TopRow = 1

    'make first data cell the active cell
    grdDoc.row = 1
    grdDoc.col = 1

End Sub

Private Sub SortByColumn(ByVal sort_column As Integer)
    
    mnuSortDocument.checked = (sort_column = flexgridColumn.col_document)
    mnuSortDescription.checked = (sort_column = flexgridColumn.col_description)
    mnuSortStartDate.checked = (sort_column = flexgridColumn.col_start_date)
    mnuSortEndDate.checked = (sort_column = flexgridColumn.col_end_date)
    mnuSortBookingStartDate.checked = (sort_column = flexgridColumn.col_booking_start_date)
    mnuSortBookingEndDate.checked = (sort_column = flexgridColumn.col_booking_end_date)
    
    'Reset the sort column to the SortedDate column (YYYYMMDD)
    Select Case sort_column
        Case flexgridColumn.col_start_date
            sort_column = flexgridColumn.col_start_date_sort
        Case flexgridColumn.col_end_date
            sort_column = flexgridColumn.col_end_date_sort
        Case flexgridColumn.col_booking_start_date
            sort_column = flexgridColumn.col_booking_start_date_sort
        Case flexgridColumn.col_booking_end_date
            sort_column = flexgridColumn.col_booking_end_date_sort
    End Select

    ' Hide the FlexGrid.
    grdDoc.Visible = False
    grdDoc.Refresh

    ' Sort using the clicked column.
    grdDoc.col = sort_column
    grdDoc.ColSel = sort_column
    grdDoc.row = 0
    grdDoc.rowsel = 0
    
    ' If this is a new sort column, sort ascending.
    ' Otherwise switch which sort order we use.
    If m_SortColumn <> sort_column Then
        m_SortOrder = flexSortGenericAscending
    ElseIf m_SortOrder = flexSortGenericAscending Then
        m_SortOrder = flexSortGenericDescending
    Else
        m_SortOrder = flexSortGenericAscending
    End If
    grdDoc.sort = m_SortOrder

    m_SortColumn = sort_column
    grdDoc.Visible = True
        
End Sub
