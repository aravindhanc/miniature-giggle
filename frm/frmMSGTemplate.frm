VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Begin VB.Form frmMSGTemplate 
   Caption         =   "Message Template Maintenance"
   ClientHeight    =   8145
   ClientLeft      =   225
   ClientTop       =   855
   ClientWidth     =   14595
   LinkTopic       =   "Form1"
   ScaleHeight     =   8145
   ScaleWidth      =   14595
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      Caption         =   "Filter Type"
      Height          =   615
      Left            =   120
      TabIndex        =   10
      Top             =   0
      Width           =   4215
      Begin MSForms.OptionButton optFilterType 
         Height          =   255
         Index           =   1
         Left            =   2160
         TabIndex        =   12
         Top             =   240
         Width           =   1815
         BackColor       =   -2147483633
         ForeColor       =   -2147483630
         DisplayStyle    =   5
         Size            =   "3201;450"
         Value           =   "0"
         Caption         =   "Action Notes"
         FontHeight      =   165
         FontCharSet     =   0
         FontPitchAndFamily=   2
      End
      Begin MSForms.OptionButton optFilterType 
         Height          =   295
         Index           =   0
         Left            =   240
         TabIndex        =   11
         Top             =   220
         Width           =   1815
         BackColor       =   -2147483633
         ForeColor       =   -2147483630
         DisplayStyle    =   5
         Size            =   "3201;520"
         Value           =   "1"
         Caption         =   "Invoice Templates"
         FontHeight      =   165
         FontCharSet     =   0
         FontPitchAndFamily=   2
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Filter Status"
      Height          =   615
      Left            =   4800
      TabIndex        =   5
      Top             =   0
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
         Caption         =   "Pending"
         Height          =   255
         Index           =   3
         Left            =   2040
         TabIndex        =   9
         Top             =   240
         Width           =   975
      End
      Begin VB.OptionButton optFilterOpenClosedAll 
         Caption         =   "All"
         Height          =   255
         Index           =   2
         Left            =   3120
         TabIndex        =   8
         Top             =   240
         Width           =   735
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
   Begin VB.CommandButton btnClose 
      Caption         =   "Close"
      Height          =   375
      Left            =   13320
      TabIndex        =   3
      Top             =   120
      Width           =   1095
   End
   Begin VB.CommandButton btnAdd 
      Caption         =   "Add ..."
      Height          =   375
      Left            =   9720
      TabIndex        =   2
      Top             =   120
      Width           =   1095
   End
   Begin VB.CommandButton btnDelete 
      Caption         =   "Delete"
      Height          =   375
      Left            =   10920
      TabIndex        =   1
      Top             =   120
      Width           =   1095
   End
   Begin VB.CommandButton btnModify 
      Caption         =   "Modify ..."
      Height          =   375
      Left            =   12120
      TabIndex        =   0
      Top             =   120
      Width           =   1095
   End
   Begin MSFlexGridLib.MSFlexGrid grdDoc 
      Height          =   7185
      Left            =   120
      TabIndex        =   4
      Top             =   720
      Width           =   14370
      _ExtentX        =   25347
      _ExtentY        =   12674
      _Version        =   393216
      SelectionMode   =   1
      AllowUserResizing=   1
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
      Begin VB.Menu mnuSortName 
         Caption         =   "Name"
      End
      Begin VB.Menu mnuSortStartDate 
         Caption         =   "Start Date"
      End
      Begin VB.Menu mnuSortEndDate 
         Caption         =   "End Date"
      End
      Begin VB.Menu mnuSortOrder 
         Caption         =   "Order"
      End
   End
   Begin VB.Menu mnuReport 
      Caption         =   "&Report"
      Begin VB.Menu mnuReportExport 
         Caption         =   "Export to Excel"
      End
   End
End
Attribute VB_Name = "frmMSGTemplate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean
Dim cusDelete           As Boolean
Dim m_SortColumn        As Integer
Dim m_SortOrder         As Integer
Public lFormHeight      As Long
Public lFormWidth       As Long

Enum flexgridTemplateColumn
    col_header
    col_template_id
    col_name
    col_start_date
    col_end_date
    col_order
    col_start_date_sort
    col_end_date_sort
End Enum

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
    LoadVBForm frmAddMSGTemplate
    frmAddMSGTemplate.Caption = "Add " & frmAddMSGTemplate.Caption
    If optFilterType(0).Value Then
        frmAddMSGTemplate.txtTemplateType = "Invoice Templates"
    Else
        frmAddMSGTemplate.txtTemplateType = "Action Notes"
    End If
    frmAddMSGTemplate.dtBookingDate(0).Value = "1/01/2000" 'day(dateTime.Now) & "/" & Month(dateTime.Now) & "/" & Year(dateTime.Now)
    frmAddMSGTemplate.dtBookingDate(1).Value = "31/12/2050"
    frmAddMSGTemplate.Show vbModal
    If gCHANGE Then
        gCHANGE = False
        Call LoadDocumentGrid
    End If
    Unload frmAddMSGTemplate
    
End Sub

Private Sub mnuOptionDelete_Click()

    Dim intResponse As Integer
    intResponse = MsgBox("Are you sure you want to delete template [#" & grdDoc.RowData(grdDoc.row) & "] '" & grdDoc.TextMatrix(grdDoc.row, flexgridColumn.col_document) & "'?", vbYesNo + vbQuestion, "Delete")
    If intResponse = vbYes Then
        Dim txtSQL$
        txtSQL$ = "DELETE FROM message_template WHERE [template_id] = " & grdDoc.RowData(grdDoc.row)
        gDB.BeginTrans
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            gDB.RollbackTrans
            Exit Sub
        End If
        gDB.CommitTrans
        Call LoadDocumentGrid
    End If
    
End Sub

Private Sub mnuOptionModify_Click()

    gMODIFY = True
    LoadVBForm frmAddMSGTemplate
    frmAddMSGTemplate.Caption = "Modify " & frmAddMSGTemplate.Caption & " [#" & Format(grdDoc.Text) & "]"
    If optFilterType(0).Value Then
        frmAddMSGTemplate.txtTemplateType = "Invoice Templates"
    Else
        frmAddMSGTemplate.txtTemplateType = "Action Notes"
    End If
    frmAddMSGTemplate.Tag = grdDoc.RowData(grdDoc.row)
    If frmAddMSGTemplate.Tag <> "0" Then
        frmAddMSGTemplate.Show vbModal
    End If
    If gCHANGE Then
        gCHANGE = False
        Call LoadDocumentGrid
    Else
        Exit Sub
    End If
    gMODIFY = False
    Unload frmAddMSGTemplate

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
        .ColSel = .Cols - 3     'Select all columns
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

Private Sub mnuSortName_Click()

    Call SortByColumn(flexgridTemplateColumn.col_name)

End Sub

Private Sub mnuSortStartDate_Click()

    Call SortByColumn(flexgridTemplateColumn.col_start_date)

End Sub

Private Sub mnuSortEndDate_Click()

    Call SortByColumn(flexgridTemplateColumn.col_end_date)

End Sub

Private Sub mnuSortOrder_Click()

    Call SortByColumn(flexgridTemplateColumn.col_order)

End Sub

Private Sub optFilterType_Click(Index As Integer)

    Call LoadDocumentGrid
    Call SortByColumn(flexgridTemplateColumn.col_header)
    cusDelete = optFilterType(0).Value
    btnDelete.enabled = cusDelete
    
End Sub

Private Sub optFilterOpenClosedAll_Click(Index As Integer)

    Call LoadDocumentGrid
    Call SortByColumn(flexgridTemplateColumn.col_header)
    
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
    mnuOptionDelete.enabled = prvDelete And cusDelete
    btnAdd.enabled = prvModify
    btnModify.enabled = prvModify
    btnDelete.enabled = prvDelete And cusDelete

End Sub

Public Sub Form_Load()

    prvRead = True
    prvModify = True
    prvDelete = True
    cusDelete = True
    
    'Set column widths (first tier)
    grdDoc.Cols = 8
    grdDoc.ColWidth(flexgridTemplateColumn.col_header) = 100                                 'nothing
    grdDoc.ColWidth(flexgridTemplateColumn.col_template_id) = 500                            'document_id
    grdDoc.ColWidth(flexgridTemplateColumn.col_name) = 5500                                  'document
    grdDoc.ColWidth(flexgridTemplateColumn.col_start_date) = 2000                            'start_date
    grdDoc.ColWidth(flexgridTemplateColumn.col_end_date) = 2000
    grdDoc.ColWidth(flexgridTemplateColumn.col_order) = 2000
    grdDoc.ColWidth(flexgridTemplateColumn.col_start_date_sort) = 0                          'start_date formatted YYYYMMDD for Sorting
    grdDoc.ColWidth(flexgridTemplateColumn.col_end_date_sort) = 0                            'end_date formatted YYYYMMDD for Sorting
    
    'Default sort
    mnuSortOrder.checked = True
    m_SortColumn = flexgridTemplateColumn.col_order
    m_SortOrder = 1
    
    'Load gridview data
    Call LoadDocumentGrid
    
    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub LoadDocumentGrid()

    Dim txtSQL$
    Dim txtGridCol$
    
    '*******************************************************************************************************************************************************************
    '*** Compose SQL Statement for message template
    
    txtSQL$ = "SELECT       template_id as [ID], " & _
                "           template_id, " & _
                "           [name], " & _
                "           start_date, " & _
                "           end_date, " & _
                "           [sort], " & _
                "           CONVERT(varchar(8), a.start_date, 112) as StartDateFormattedForSort, " & _
                "           CONVERT(varchar(8), a.end_date, 112) as EndDateFormattedForSort " & _
                "FROM message_template a "
                
    '*** Filter on Invoice Templates or Action Notes settings
    If optFilterType(0).Value Then
        txtSQL$ = txtSQL$ & "WHERE [type] = 'Invoice Templates'"
    Else
        txtSQL$ = txtSQL$ & "WHERE [type] = 'Action Notes'"
    End If

    '*** Filter on Open, Closed or All settings
    If optFilterOpenClosedAll(0).Value Then '*** Show Open
        txtSQL$ = txtSQL$ & " AND getdate() between a.start_date and a.end_date "
    ElseIf optFilterOpenClosedAll(1).Value Then '*** Show Closed
        txtSQL$ = txtSQL$ & " AND getdate() >= a.end_date "
    ElseIf optFilterOpenClosedAll(3).Value Then '*** Show Pending
        txtSQL$ = txtSQL$ & " AND a.start_date > getdate() "
    Else
        'All must be selected, so don't apply any filter
    End If
    txtSQL$ = txtSQL$ & " ORDER BY a.sort"
    
    '*** End of SQL Statement
    '*******************************************************************************************************************************************************************
    
    txtGridCol$ = "Id" & vbTab & _
                  "Name" & vbTab & _
                  "Start Date" & vbTab & _
                  "End Date" & vbTab & _
                  "Order" & vbTab

    Call CLEARGrid(grdDoc, txtGridCol$)
    Call LoadGrid(grdDoc, txtSQL$, txtGridCol$)

    'display first row
    grdDoc.TopRow = 1

    'make first data cell the active cell
    grdDoc.row = 1
    grdDoc.col = 1

End Sub

Private Sub SortByColumn(ByVal sort_column As Integer)
    
    mnuSortName.checked = (sort_column = flexgridTemplateColumn.col_name)
    mnuSortStartDate.checked = (sort_column = flexgridTemplateColumn.col_start_date)
    mnuSortEndDate.checked = (sort_column = flexgridTemplateColumn.col_end_date)
    mnuSortOrder.checked = (sort_column = flexgridTemplateColumn.col_order)
    
    'Reset the sort column to the SortedDate column (YYYYMMDD)
    Select Case sort_column
        Case flexgridTemplateColumn.col_start_date
            sort_column = flexgridTemplateColumn.col_start_date_sort
        Case flexgridTemplateColumn.col_end_date
            sort_column = flexgridTemplateColumn.col_end_date_sort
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


