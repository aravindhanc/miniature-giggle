VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAMACategory 
   Caption         =   "AMA Category List Setup"
   ClientHeight    =   8025
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11025
   LinkTopic       =   "Form1"
   ScaleHeight     =   8025
   ScaleWidth      =   11025
   StartUpPosition =   3  'Windows Default
   Begin MSComCtl2.DTPicker dtEndDate 
      Height          =   255
      Left            =   2160
      TabIndex        =   7
      Top             =   7320
      Visible         =   0   'False
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   450
      _Version        =   393216
      Format          =   59768835
      CurrentDate     =   40065
   End
   Begin VB.TextBox txtEventCode 
      BorderStyle     =   0  'None
      Height          =   285
      Left            =   4080
      MaxLength       =   100
      TabIndex        =   8
      Top             =   7320
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.ComboBox cmbCharter 
      Height          =   315
      Left            =   7440
      TabIndex        =   10
      Top             =   7320
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox txtGroupCode 
      BorderStyle     =   0  'None
      Height          =   285
      Left            =   5760
      MaxLength       =   100
      TabIndex        =   9
      Top             =   7320
      Visible         =   0   'False
      Width           =   1455
   End
   Begin MSComCtl2.DTPicker dtStartDate 
      Height          =   255
      Left            =   480
      TabIndex        =   6
      Top             =   7320
      Visible         =   0   'False
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   450
      _Version        =   393216
      Format          =   59768835
      CurrentDate     =   40065
   End
   Begin MSFlexGridLib.MSFlexGrid grdCategoryDates 
      Height          =   2535
      Left            =   240
      TabIndex        =   5
      Top             =   4080
      Width           =   10455
      _ExtentX        =   18441
      _ExtentY        =   4471
      _Version        =   393216
      Cols            =   6
      AllowBigSelection=   0   'False
      FocusRect       =   2
   End
   Begin VB.Frame Frame2 
      Height          =   3375
      Left            =   120
      TabIndex        =   19
      Top             =   3840
      Width           =   10695
      Begin VB.CommandButton cmdDelete 
         Caption         =   "Delete"
         Height          =   375
         Left            =   5880
         TabIndex        =   12
         Top             =   2880
         Width           =   1095
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "Add"
         Height          =   375
         Left            =   4440
         TabIndex        =   11
         Top             =   2880
         Width           =   1095
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "Save"
         Height          =   375
         Left            =   9480
         TabIndex        =   13
         Top             =   2880
         Width           =   1095
      End
   End
   Begin VB.Frame Frame1 
      Height          =   3495
      Left            =   120
      TabIndex        =   15
      Top             =   120
      Width           =   10815
      Begin VB.ListBox lstContractType 
         Height          =   2790
         Left            =   120
         TabIndex        =   0
         Top             =   480
         Width           =   2175
      End
      Begin VB.ListBox lstCategory 
         Height          =   2790
         Left            =   2400
         TabIndex        =   1
         Top             =   480
         Width           =   3135
      End
      Begin VB.CheckBox chkActive 
         Caption         =   "Show Active AMA Cateory Names Only"
         Height          =   255
         Left            =   5640
         TabIndex        =   2
         Top             =   480
         Value           =   1  'Checked
         Width           =   3375
      End
      Begin VB.TextBox txtCategory 
         Height          =   285
         Left            =   8040
         MaxLength       =   100
         TabIndex        =   4
         Top             =   1320
         Width           =   2655
      End
      Begin VB.CommandButton cmdAddCategory 
         Caption         =   "<< Add AMA CategoryName"
         Height          =   255
         Left            =   5640
         TabIndex        =   3
         Top             =   1320
         Width           =   2295
      End
      Begin VB.Label Label2 
         Caption         =   "Please contact Help Odyssey if you wish to modify/delete an AMA Category Name or make an AMA Category Name inactive."
         Height          =   495
         Left            =   5640
         TabIndex        =   18
         Top             =   1800
         Width           =   4575
      End
      Begin VB.Label Label1 
         Caption         =   "Contract Type"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   17
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label Label1 
         Caption         =   "AMA Category Name"
         Height          =   255
         Index           =   1
         Left            =   2400
         TabIndex        =   16
         Top             =   240
         Width           =   1695
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "Close"
      Height          =   375
      Left            =   9600
      TabIndex        =   14
      Top             =   7440
      Width           =   1095
   End
End
Attribute VB_Name = "frmAMACategory"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim currRow As Integer
Dim currCol As Integer

Private Sub chkActive_Click()
    
    If lstContractType.ListIndex < 0 Then
        MsgBox "Please select a contract type.", vbOKOnly, GetAppTitle
        Exit Sub
    End If

    'Reload Category Name
    Call loadCategory

End Sub

Private Sub cmbCharter_LostFocus()
Dim i As Integer
Dim sel As Integer
        
    'Place the selected item into the Cell
    grdCategoryDates.TextMatrix(currRow, currCol) = cmbCharter.Text
    
    'Determine the itemdata value(based on the text in the combo box)
    For i = 0 To cmbCharter.ListCount - 1
        If StrComp(Trim$(cmbCharter.List(i)), cmbCharter.Text, 1) = 0 Then
            sel = i
            Exit For
        End If
    Next i
    'Set the value of the charter value
    grdCategoryDates.TextMatrix(currRow, currCol + 1) = i
    
    cmbCharter.Visible = False
    cmbCharter.ZOrder (1)
End Sub

Private Sub cmdAdd_Click()
    
    'Reset the last blank row
    If grdCategoryDates.Rows = 2 And (grdCategoryDates.TextMatrix(1, 1) = "" Or grdCategoryDates.TextMatrix(1, 2) = "" Or grdCategoryDates.TextMatrix(1, 5) = "") Then
        If grdCategoryDates.TextMatrix(1, 1) = "" Then
            grdCategoryDates.TextMatrix(1, 1) = Format(Now, gDateFmt)
        End If
        If grdCategoryDates.TextMatrix(1, 2) = "" Then
            grdCategoryDates.TextMatrix(1, 2) = Format(Now, gDateFmt)
        End If
        If grdCategoryDates.TextMatrix(1, 5) = "" Then
            grdCategoryDates.TextMatrix(1, 5) = "None"
        End If
        grdCategoryDates.TextMatrix(1, 6) = "0"
    Else
        'Add a new row
        grdCategoryDates.Rows = grdCategoryDates.Rows + 1
        
        grdCategoryDates.TextMatrix(grdCategoryDates.Rows - 1, 1) = Format(Now, gDateFmt)
        grdCategoryDates.TextMatrix(grdCategoryDates.Rows - 1, 2) = Format(Now, gDateFmt)
        grdCategoryDates.TextMatrix(grdCategoryDates.Rows - 1, 5) = "None"
        grdCategoryDates.TextMatrix(grdCategoryDates.Rows - 1, 6) = "0"
    End If
End Sub

Private Sub cmdAddCategory_Click()
Dim txtSQL As String

    If lstContractType.ListIndex < 0 Then
        MsgBox "Please select a contract type.", vbOKOnly, GetAppTitle
        Exit Sub
    End If

    If Trim(txtCategory.Text) <> "" Then
        'Save the category
        txtSQL = "INSERT INTO dbo.resco_category (contract_type, category_name, active) VALUES (" & lstContractType.ItemData(lstContractType.ListIndex) & ", '" & Trim(txtCategory.Text) & "', 1)"
        If ATTEMPT(0, TRANSACTION, txtSQL, False) < 0 Then Exit Sub
        
        txtCategory.Text = ""
        
        'Reload Category Name
        Call loadCategory
    Else
        MsgBox "Please enter a valid category name.", vbOKOnly, GetAppTitle
        Exit Sub
    End If

End Sub

Private Sub cmdDelete_Click()
    
    If grdCategoryDates.Rows = 2 Then
        grdCategoryDates.TextMatrix(1, 1) = ""
        grdCategoryDates.TextMatrix(1, 2) = ""
        grdCategoryDates.TextMatrix(1, 3) = ""
        grdCategoryDates.TextMatrix(1, 4) = ""
        grdCategoryDates.TextMatrix(1, 5) = ""
        grdCategoryDates.TextMatrix(1, 6) = ""
    Else
        grdCategoryDates.RemoveItem grdCategoryDates.row
    End If

End Sub

Private Sub cmdExit_Click()

    Unload Me

End Sub

Private Sub cmdSave_Click()
Dim txtSQL As String
Dim i As Integer

    If lstContractType.ListIndex < 0 Then
        MsgBox "Please select a Contract Type.", vbOKOnly, GetAppTitle
        Exit Sub
    End If
    
    If lstCategory.ListIndex < 0 Then
        MsgBox "Please select a Category.", vbOKOnly, GetAppTitle
        Exit Sub
    End If
    
    If grdCategoryDates.Rows = 2 And (grdCategoryDates.TextMatrix(1, 1) = "" And grdCategoryDates.TextMatrix(1, 2) = "" And grdCategoryDates.TextMatrix(1, 3) = "" And grdCategoryDates.TextMatrix(1, 4) = "" And grdCategoryDates.TextMatrix(1, 5) = "") Then
        'Do nothing
    Else
        'Loop through all the rows
        For i = 1 To grdCategoryDates.Rows - 1
            If grdCategoryDates.TextMatrix(i, 1) = "" Or grdCategoryDates.TextMatrix(i, 2) = "" Or grdCategoryDates.TextMatrix(i, 3) = "" Or grdCategoryDates.TextMatrix(i, 5) = "" Then
                Call MsgBox("The data is incomplete. Please enter the missing data.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
        Next i
    End If
    
    'Validate Date Ranges in all the rows
    For i = 1 To grdCategoryDates.Rows - 1
        If CDate(grdCategoryDates.TextMatrix(i, 1)) > CDate(grdCategoryDates.TextMatrix(i, 2)) Then
            MsgBox "Invalid Date Range Entered.", vbOKOnly, GetAppTitle
            Exit Sub
        End If
    Next i
    
    txtSQL = "DELETE FROM dbo.resco_category_dates WHERE category_id = " & lstCategory.ItemData(lstCategory.ListIndex)
    'Loop through all the rows
    For i = 1 To grdCategoryDates.Rows - 1
        If grdCategoryDates.TextMatrix(i, 1) <> "" Then
            txtSQL = txtSQL & "; INSERT INTO dbo.resco_category_dates (category_id, start_date, end_date, event_code, group_code, charter_type) VALUES (" & lstCategory.ItemData(lstCategory.ListIndex) & ", '" & grdCategoryDates.TextMatrix(i, 1) & "', '" & grdCategoryDates.TextMatrix(i, 2) & "', '" & Trim(grdCategoryDates.TextMatrix(i, 3)) & "', '" & grdCategoryDates.TextMatrix(i, 4) & "', " & grdCategoryDates.TextMatrix(i, 6) & ")"
        End If
    Next i
    gDB.BeginTrans
    If ATTEMPT(0, TRANSACTION, txtSQL, False) < 0 Then
        Call MsgBox("There was an error during the Save. Please try again.", vbOKOnly, GetAppTitle)
        gDB.RollbackTrans
        Exit Sub
    End If
    gDB.CommitTrans
    
    'Load Dates and event codes
    Call loadDates
    
    Call MsgBox("Successfully saved.", vbOKOnly, GetAppTitle)
    
End Sub

Private Sub dtEndDate_LostFocus()
    'Place the selected item into the Cell
    grdCategoryDates.TextMatrix(currRow, currCol) = Format(dtEndDate.Value, gDateFmt)
    dtEndDate.Visible = False
    dtEndDate.ZOrder (1)
End Sub

Private Sub dtStartDate_LostFocus()
    'Place the selected item into the Cell
    grdCategoryDates.TextMatrix(currRow, currCol) = Format(dtStartDate.Value, gDateFmt)
    dtStartDate.Visible = False
    dtStartDate.ZOrder (1)
End Sub

Private Sub Form_Load()
Dim txtSQL As String

    'Load contract type box
    txtSQL = "SELECT id, description FROM dbo.lookup (nolock) WHERE type= 'CONTRACT TYPE' AND id NOT IN (0, 3, 4, 6, 11, 12) ORDER BY description"
    Call LoadBox(lstContractType, txtSQL, -1)

    'Load charter box
    txtSQL = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'AMA CHARTER TYPE' AND id > 0 "
    Call LoadBox_wText(cmbCharter, txtSQL, 0, "None")

    dtStartDate.Format = dtpCustom
    dtStartDate.CustomFormat = gDateFmt
    dtStartDate.Value = Format(Now, gDateFmt)

    dtEndDate.Format = dtpCustom
    dtEndDate.CustomFormat = gDateFmt
    dtEndDate.Value = Format(Now, gDateFmt)

    grdCategoryDates.Cols = 7
    grdCategoryDates.ColWidth(0) = 100    'category_id (hidden)
    grdCategoryDates.ColWidth(1) = 1600 'start date
    grdCategoryDates.ColWidth(2) = 1600 'end date
    grdCategoryDates.ColWidth(3) = 3000 'event code
    grdCategoryDates.ColWidth(4) = 2500 'group code
    grdCategoryDates.ColWidth(5) = 1500 'charter description
    grdCategoryDates.ColWidth(6) = 0    'charter type (hidden)

End Sub

Private Sub grdCategoryDates_Click()
    dtStartDate.Visible = False
    dtEndDate.Visible = False
    txtEventCode.Visible = False
    txtGroupCode.Visible = False
    cmbCharter.Visible = False

    If grdCategoryDates.col = 1 Then
        'Start Date
        currRow = grdCategoryDates.row
        currCol = grdCategoryDates.col
        dtStartDate.width = grdCategoryDates.cellwidth
        dtStartDate.Left = grdCategoryDates.CellLeft + grdCategoryDates.Left
        dtStartDate.Top = grdCategoryDates.CellTop + grdCategoryDates.Top
        If grdCategoryDates.Text = "" Then
            dtStartDate.Value = Format(Now, gDateFmt)
        Else
            dtStartDate.Value = grdCategoryDates.Text
        End If
        dtStartDate.Visible = True
        dtStartDate.SetFocus
        dtStartDate.ZOrder (0)
    ElseIf grdCategoryDates.col = 2 Then
        'End Date
        currRow = grdCategoryDates.row
        currCol = grdCategoryDates.col
        dtEndDate.width = grdCategoryDates.cellwidth
        dtEndDate.Left = grdCategoryDates.CellLeft + grdCategoryDates.Left
        dtEndDate.Top = grdCategoryDates.CellTop + grdCategoryDates.Top
        If grdCategoryDates.Text = "" Then
            dtEndDate.Value = Format(Now, gDateFmt)
        Else
            dtEndDate.Value = grdCategoryDates.Text
        End If
        dtEndDate.Visible = True
        dtEndDate.SetFocus
        dtEndDate.ZOrder (0)
    ElseIf grdCategoryDates.col = 3 Then
        'Event Code
        currRow = grdCategoryDates.row
        currCol = grdCategoryDates.col
        txtEventCode.width = grdCategoryDates.cellwidth
        txtEventCode.Left = grdCategoryDates.CellLeft + grdCategoryDates.Left
        txtEventCode.Top = grdCategoryDates.CellTop + grdCategoryDates.Top
        txtEventCode.Text = grdCategoryDates.Text
        txtEventCode.Visible = True
        txtEventCode.SetFocus
        txtEventCode.ZOrder (0)
    ElseIf grdCategoryDates.col = 4 Then
        'Group Code
        currRow = grdCategoryDates.row
        currCol = grdCategoryDates.col
        txtGroupCode.width = grdCategoryDates.cellwidth
        txtGroupCode.Left = grdCategoryDates.CellLeft + grdCategoryDates.Left
        txtGroupCode.Top = grdCategoryDates.CellTop + grdCategoryDates.Top
        txtGroupCode.Text = grdCategoryDates.Text
        txtGroupCode.Visible = True
        txtGroupCode.SetFocus
        txtGroupCode.ZOrder (0)
    ElseIf grdCategoryDates.col = 5 Then
        'Charter Type
        currRow = grdCategoryDates.row
        currCol = grdCategoryDates.col
        cmbCharter.width = grdCategoryDates.cellwidth
        cmbCharter.Left = grdCategoryDates.CellLeft + grdCategoryDates.Left
        cmbCharter.Top = grdCategoryDates.CellTop + grdCategoryDates.Top
        If grdCategoryDates.Text = "" Then
            cmbCharter.ListIndex = 0
        Else
            cmbCharter.Text = grdCategoryDates.Text
        End If
        cmbCharter.Visible = True
        cmbCharter.SetFocus
        cmbCharter.ZOrder (0)
    End If
End Sub

Private Sub lstCategory_Click()
Dim txtSQL As String

    If lstContractType.ListIndex < 0 Then
        MsgBox "Please select a Contract Type.", vbOKOnly, GetAppTitle
        Exit Sub
    End If
    
    'Load Dates and event codes
    Call loadDates
    
End Sub

Private Sub lstContractType_Click()
Dim i As Integer

    If lstContractType.ListIndex < 0 Then
        MsgBox "Please select a Contract Type.", vbOKOnly, GetAppTitle
        Exit Sub
    End If
        
    'Reload Category Name
    Call loadCategory
    
    'Remove all rows from the grid
    If grdCategoryDates.Rows > 1 Then
        'For i = 1 To grdCategoryDates.Rows - 2
        '    grdCategoryDates.RemoveItem i
        'Next i
        For i = grdCategoryDates.Rows To 3 Step -1
            grdCategoryDates.RemoveItem i
        Next i
        
        grdCategoryDates.TextMatrix(1, 1) = ""
        grdCategoryDates.TextMatrix(1, 2) = ""
        grdCategoryDates.TextMatrix(1, 3) = ""
        grdCategoryDates.TextMatrix(1, 4) = ""
        grdCategoryDates.TextMatrix(1, 5) = ""
        grdCategoryDates.TextMatrix(1, 6) = ""
    End If

End Sub
Private Sub loadDates()
Dim txtSQL As String
Dim i As Integer

    'Remove all rows from the grid
    If grdCategoryDates.Rows > 1 Then
        For i = grdCategoryDates.Rows To 3 Step -1
            grdCategoryDates.RemoveItem i
        Next i
        
        grdCategoryDates.TextMatrix(1, 1) = ""
        grdCategoryDates.TextMatrix(1, 2) = ""
        grdCategoryDates.TextMatrix(1, 3) = ""
        grdCategoryDates.TextMatrix(1, 4) = ""
        grdCategoryDates.TextMatrix(1, 5) = ""
        grdCategoryDates.TextMatrix(1, 6) = ""
    End If

    'Load the grid with the dates and event codes
    txtSQL = "SELECT category_id, start_date, end_date, event_code, group_code, charter_desc, charter_type FROM dbo.resco_category_dates_view WHERE category_id = " & lstCategory.ItemData(lstCategory.ListIndex) & " ORDER BY start_date, end_date"
    Call LoadGrid(grdCategoryDates, txtSQL, "Start" & vbTab & "End" & vbTab & "Event Code" & vbTab & "Group Code" & vbTab & "Charter Type" & vbTab & "CharterTypeId")

End Sub
Private Sub loadCategory()
Dim txtSQL As String

    If chkActive.Value = 1 Then
        txtSQL = "SELECT category_id, category_name FROM dbo.resco_category (nolock) WHERE contract_type = " & lstContractType.ItemData(lstContractType.ListIndex) & " AND active = 1 ORDER BY category_name"
    Else
        txtSQL = "SELECT category_id, category_name = case when active = 1 then category_name else category_name + '  (inactive)' end FROM dbo.resco_category (nolock) WHERE contract_type = " & lstContractType.ItemData(lstContractType.ListIndex) & " ORDER BY category_name"
    End If
    'Load Category Name box
    Call LoadBox(lstCategory, txtSQL, -1)

End Sub

Private Sub txtEventCode_LostFocus()
    'Place the selected item into the Cell
    grdCategoryDates.TextMatrix(currRow, currCol) = txtEventCode.Text
    txtEventCode.Visible = False
    txtEventCode.Text = ""
    txtEventCode.ZOrder (1)
End Sub

Private Sub txtGroupCode_LostFocus()
    'Place the selected item into the Cell
    grdCategoryDates.TextMatrix(currRow, currCol) = txtGroupCode.Text
    txtGroupCode.Visible = False
    txtGroupCode.Text = ""
    txtGroupCode.ZOrder (1)
End Sub
