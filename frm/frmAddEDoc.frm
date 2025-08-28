VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAddEDoc 
   Caption         =   "Invoice Attachment"
   ClientHeight    =   9180
   ClientLeft      =   480
   ClientTop       =   450
   ClientWidth     =   12315
   LinkTopic       =   "Form1"
   ScaleHeight     =   9180
   ScaleWidth      =   12315
   StartUpPosition =   1  'CenterOwner
   Begin VB.CheckBox chkClubNo 
      Caption         =   "** Only available when Club# exist."
      ForeColor       =   &H00808080&
      Height          =   195
      Left            =   8280
      TabIndex        =   12
      Top             =   2880
      Width           =   3615
   End
   Begin VB.TextBox txtFileName 
      BackColor       =   &H00FFFFFF&
      Height          =   525
      Left            =   240
      TabIndex        =   43
      Top             =   1680
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.CommandButton btnPreview 
      Caption         =   "&Preview"
      Enabled         =   0   'False
      Height          =   285
      Left            =   4800
      TabIndex        =   1
      Top             =   720
      Width           =   975
   End
   Begin VB.CommandButton btnBrowse 
      Caption         =   "&Browse ..."
      Height          =   285
      Left            =   5880
      TabIndex        =   0
      Top             =   720
      Width           =   975
   End
   Begin MSComDlg.CommonDialog filOpenFile 
      Left            =   240
      Top             =   2280
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "PDF files (*.pdf) |*.pdf"
   End
   Begin VB.CommandButton btnSave 
      Caption         =   "&Save"
      Height          =   375
      Left            =   9600
      TabIndex        =   13
      Top             =   8640
      Width           =   1095
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   10920
      TabIndex        =   14
      Top             =   8640
      Width           =   1095
   End
   Begin VB.CheckBox chkTrade 
      Caption         =   "Travel Trade"
      Height          =   195
      Left            =   2280
      TabIndex        =   3
      Top             =   840
      Width           =   1215
   End
   Begin VB.CheckBox chkInternal 
      Caption         =   "Internal"
      Height          =   195
      Left            =   1200
      TabIndex        =   2
      Top             =   840
      Value           =   1  'Checked
      Width           =   1215
   End
   Begin VB.Frame Frame3 
      Caption         =   "Optional"
      Height          =   1215
      Left            =   7080
      TabIndex        =   24
      Top             =   2160
      Width           =   4935
      Begin VB.CommandButton btnClear 
         Caption         =   "Clear"
         Height          =   285
         Left            =   3800
         TabIndex        =   10
         Top             =   360
         Width           =   855
      End
      Begin VB.CommandButton btnSelect 
         Caption         =   "Select"
         Height          =   285
         Left            =   2855
         TabIndex        =   9
         Top             =   360
         Width           =   855
      End
      Begin VB.TextBox txtSupplierId 
         BackColor       =   &H00FFFFFF&
         Enabled         =   0   'False
         Height          =   285
         Left            =   1200
         TabIndex        =   11
         Top             =   360
         Width           =   1575
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         Caption         =   "Club #:"
         Height          =   255
         Left            =   120
         TabIndex        =   26
         Top             =   720
         Width           =   975
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         Caption         =   "Supplier Id:"
         Height          =   255
         Left            =   120
         TabIndex        =   25
         Top             =   360
         Width           =   975
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Booking Date"
      Height          =   855
      Left            =   7080
      TabIndex        =   18
      Top             =   240
      Width           =   4935
      Begin MSComCtl2.DTPicker dtBookingDate 
         Height          =   285
         Index           =   0
         Left            =   720
         TabIndex        =   7
         Top             =   360
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   503
         _Version        =   393216
         Format          =   50200577
         CurrentDate     =   41451
      End
      Begin MSComCtl2.DTPicker dtBookingDate 
         Height          =   285
         Index           =   1
         Left            =   3000
         TabIndex        =   8
         Top             =   360
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   503
         _Version        =   393216
         Format          =   50200577
         CurrentDate     =   41451
      End
      Begin VB.Label Label6 
         Caption         =   "Start:"
         Height          =   255
         Left            =   240
         TabIndex        =   23
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label Label5 
         Caption         =   "End:"
         Height          =   255
         Left            =   2520
         TabIndex        =   22
         Top             =   360
         Width           =   1335
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Departure Date"
      Height          =   855
      Left            =   7080
      TabIndex        =   19
      Top             =   1200
      Width           =   4935
      Begin MSComCtl2.DTPicker dtPackageDate 
         Height          =   285
         Index           =   0
         Left            =   720
         TabIndex        =   5
         Top             =   360
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   503
         _Version        =   393216
         Format          =   50200577
         CurrentDate     =   41451
      End
      Begin MSComCtl2.DTPicker dtPackageDate 
         Height          =   285
         Index           =   1
         Left            =   3000
         TabIndex        =   6
         Top             =   360
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   503
         _Version        =   393216
         Format          =   50200577
         CurrentDate     =   41451
      End
      Begin VB.Label Label9 
         Caption         =   "Start:"
         Height          =   255
         Left            =   240
         TabIndex        =   27
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label Label4 
         Caption         =   "End:"
         Height          =   255
         Left            =   2520
         TabIndex        =   21
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label Label3 
         Caption         =   "Start:"
         Height          =   255
         Left            =   240
         TabIndex        =   20
         Top             =   840
         Width           =   1335
      End
   End
   Begin VB.TextBox txtDescr 
      BackColor       =   &H00FFFFFF&
      Height          =   1845
      Left            =   1200
      MaxLength       =   80
      TabIndex        =   4
      Top             =   1200
      Width           =   5655
   End
   Begin VB.TextBox txtDocument 
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   17
      Top             =   360
      Width           =   5655
   End
   Begin VB.Frame fraInvoice 
      Height          =   4335
      Index           =   0
      Left            =   360
      TabIndex        =   47
      Top             =   3960
      Width           =   11535
      Begin VB.CommandButton cmdPackage 
         Caption         =   "Add"
         Height          =   315
         Index           =   0
         Left            =   9360
         TabIndex        =   50
         Top             =   245
         Width           =   885
      End
      Begin VB.CommandButton cmdPackage 
         Caption         =   "Delete"
         Height          =   315
         Index           =   1
         Left            =   10485
         TabIndex        =   49
         Top             =   245
         Width           =   885
      End
      Begin VB.ComboBox cmbPackage 
         Height          =   315
         Left            =   150
         TabIndex        =   48
         Text            =   "cmbPackage"
         Top             =   250
         Width           =   9030
      End
      Begin MSFlexGridLib.MSFlexGrid grdPackage 
         Height          =   3600
         Left            =   120
         TabIndex        =   51
         Top             =   630
         Width           =   11280
         _ExtentX        =   19897
         _ExtentY        =   6350
         _Version        =   393216
         Cols            =   3
         SelectionMode   =   1
      End
   End
   Begin VB.Frame fraInvoice 
      Height          =   4335
      Index           =   1
      Left            =   360
      TabIndex        =   29
      Top             =   3960
      Width           =   11535
      Begin VB.ListBox lstBrand 
         Columns         =   2
         Height          =   3885
         Left            =   150
         Style           =   1  'Checkbox
         TabIndex        =   30
         Top             =   260
         Width           =   11235
      End
   End
   Begin VB.Frame fraInvoice 
      Height          =   4335
      Index           =   2
      Left            =   360
      TabIndex        =   33
      Top             =   3960
      Width           =   11535
      Begin VB.ListBox lstTourMarket 
         Columns         =   2
         Height          =   3885
         Left            =   150
         Style           =   1  'Checkbox
         TabIndex        =   34
         Top             =   260
         Width           =   11235
      End
   End
   Begin VB.Frame fraInvoice 
      Height          =   4335
      Index           =   3
      Left            =   360
      TabIndex        =   31
      Top             =   3960
      Width           =   11535
      Begin VB.ListBox lstPackageType 
         Columns         =   2
         Height          =   3885
         Left            =   150
         Style           =   1  'Checkbox
         TabIndex        =   32
         Top             =   260
         Width           =   11235
      End
   End
   Begin VB.Frame fraInvoice 
      Height          =   4335
      Index           =   4
      Left            =   360
      TabIndex        =   35
      Top             =   3960
      Width           =   11535
      Begin VB.ListBox lstTourClass 
         Columns         =   2
         Height          =   3885
         Left            =   150
         Style           =   1  'Checkbox
         TabIndex        =   36
         Top             =   260
         Width           =   11235
      End
   End
   Begin VB.Frame fraInvoice 
      Height          =   4335
      Index           =   5
      Left            =   360
      TabIndex        =   37
      Top             =   3960
      Width           =   11535
      Begin VB.ListBox lstCustomerType 
         Columns         =   2
         Height          =   3885
         Left            =   150
         Style           =   1  'Checkbox
         TabIndex        =   38
         Top             =   260
         Width           =   11235
      End
   End
   Begin VB.Frame fraInvoice 
      Height          =   4335
      Index           =   6
      Left            =   360
      TabIndex        =   39
      Top             =   3960
      Width           =   11535
      Begin VB.ListBox lstCustomerMarket 
         Columns         =   2
         Height          =   3885
         Left            =   150
         Style           =   1  'Checkbox
         TabIndex        =   40
         Top             =   260
         Width           =   11235
      End
   End
   Begin VB.Frame fraInvoice 
      Height          =   4335
      Index           =   7
      Left            =   360
      TabIndex        =   41
      Top             =   3960
      Width           =   11535
      Begin VB.ListBox lstOffice 
         Columns         =   2
         Height          =   3885
         Left            =   150
         Style           =   1  'Checkbox
         TabIndex        =   42
         Top             =   260
         Width           =   11235
      End
   End
   Begin VB.Frame fraInvoice 
      Height          =   4335
      Index           =   8
      Left            =   360
      TabIndex        =   44
      Top             =   3960
      Width           =   11535
      Begin VB.ListBox lstDepartment 
         Columns         =   2
         Height          =   3885
         Left            =   150
         Style           =   1  'Checkbox
         TabIndex        =   45
         Top             =   260
         Width           =   11235
      End
   End
   Begin MSComctlLib.TabStrip tabInvoice 
      Height          =   4815
      Left            =   240
      TabIndex        =   28
      Top             =   3600
      Width           =   11775
      _ExtentX        =   20770
      _ExtentY        =   8493
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   9
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Package"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Brand"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Tour Market"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab4 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Package Type"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab5 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Tour Classification"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab6 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Customer Type"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab7 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Customer Market"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab8 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Office"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab9 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Department"
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin VB.Label lblCharCount 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "80 character(s) remaining."
      Height          =   255
      Left            =   2760
      TabIndex        =   46
      Top             =   3120
      Width           =   4095
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      Caption         =   "Description:"
      Height          =   255
      Left            =   -120
      TabIndex        =   16
      Top             =   1200
      Width           =   1215
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Document:"
      Height          =   255
      Left            =   -120
      TabIndex        =   15
      Top             =   360
      Width           =   1215
   End
End
Attribute VB_Name = "frmAddEDoc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' dc-mod #1605  2013-06-27  Create Invoice PDF attachments User Interface
' dc-mod #1605  2013-07-09  Limit description field to 80 chars.

Option Explicit

Dim Loading                     As Integer
Dim Callfrm                     As Form
Dim save_flag                   As Boolean
Dim eDocsPath                   As String
Public lFormHeight              As Long
Public lFormWidth               As Long

Private Type Document
    Brand As String
    TourMarket As String
    Package As String
    PackageType As String
    TourClass As String
    CustomerType As String
    CustomerMarket As String
    Office As String
    Department As String
End Type

Dim docu As Document

Private Sub lstBrand_Click()

    Call ToggleSelectAll(lstBrand)

End Sub

Private Sub lstTourMarket_Click()

    Call ToggleSelectAll(lstTourMarket)

End Sub

Private Sub lstPackageType_Click()

    Call ToggleSelectAll(lstPackageType)

End Sub

Private Sub lstTourClass_Click()

    Call ToggleSelectAll(lstTourClass)

End Sub

Private Sub lstCustomerType_Click()
    
    Call ToggleSelectAll(lstCustomerType)
    
End Sub

Private Sub lstCustomerMarket_Click()

    Call ToggleSelectAll(lstCustomerMarket)

End Sub

Private Sub lstOffice_Click()

    Call ToggleSelectAll(lstOffice)

End Sub

Private Sub lstDepartment_Click()

    Call ToggleSelectAll(lstDepartment)

End Sub

Private Sub tabInvoice_Click()

If (tabInvoice.SelectedItem.Index > 1 And tabInvoice.SelectedItem.Index <= 5) And (grdPackage.Rows > (grdPackage.FixedRows + 1)) Then
    Call MsgBox("Package filtering is not applicable when a specific package has been selected.", vbOKOnly, GetAppTitle)
    tabInvoice.SelectedItem = tabInvoice.tabs(1)
Else
    fraInvoice(tabInvoice.SelectedItem.Index - 1).ZOrder 0
End If

End Sub

Private Sub btnBrowse_Click()

    With filOpenFile
        .fileName = ""
        .ShowSave
    End With
    If Len(filOpenFile.fileName) > 0 Then
        If (fileLen(filOpenFile.fileName) / 1024) < 701 Then
            Dim arr
            arr = Split(filOpenFile.fileName, "\")
            If Not FileExist(eDocsPath & arr(UBound(arr))) Then
                txtDocument.Text = arr(UBound(arr))
                txtDescr.Text = arr(UBound(arr))
                txtFileName.Text = filOpenFile.fileName
                btnPreview.enabled = True
            Else
                txtDocument.Text = ""
                txtFileName.Text = ""
                btnPreview.enabled = False
                MsgBox "Document '" & arr(UBound(arr)) & "' already exist."
            End If
        Else
            txtDocument.Text = ""
            txtFileName.Text = ""
            btnPreview.enabled = False
            MsgBox ("File size must be less than or equal to 700KB.")
        End If
    End If
    
End Sub

Private Sub btnPreview_Click()

    If FileExist(txtFileName.Text) Then
        ShellExecute hwnd, "open", txtFileName.Text, vbNullString, vbNullString, 1
    Else
        MsgBox "Document '" & txtDocument.Text & "' does not exist."
    End If

End Sub

Private Sub btnSelect_Click()

        gCHANGE = False
        LoadVBForm frmFindRefSel
        frmFindRefSel.Tag = Me.Tag
        frmFindRefSel.optRef(0).enabled = False
        frmFindRefSel.optRef(1).Value = True
        frmFindRefSel.Show vbModal
        If gCHANGE Then
            If frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.row) > 0 Then
                frmFindRefSel.grdRef.col = 1
                If InStr(frmFindRefSel.grdRef.Text, ",") > 0 Then
                    txtSupplierId.Text = frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.row)
                Else
                    txtSupplierId.Text = Val(frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.row))
                End If
            End If
            Unload frmFindRefSel
            Set frmFindRefSel = Nothing
        End If

End Sub

Private Sub btnClear_Click()

    txtSupplierId.Text = ""

End Sub

Private Sub btnCancel_Click()

    Unload Me
    
End Sub

Private Sub btnSave_Click()
    
    Dim errMessage
    Dim i As Integer
    Dim x As Integer
    Dim array_split() As String
    Dim txtSQL$
    Dim brand_id, pckg_id, pckg_type, tour_market_id, tour_classification_id
    Dim customer_type, customer_market, booking_office, booking_department
    
    If Len(txtFileName.Text) = 0 Then
        errMessage = errMessage & "- Select a document" & vbCrLf
    End If
    If Len(txtDescr.Text) = 0 Then
        errMessage = errMessage & "- Enter description" & vbCrLf
    End If
    If dtPackageDate(0).Value > dtPackageDate(1).Value Then
        errMessage = errMessage & "- Package date range" & vbCrLf
    End If
    If dtBookingDate(0).Value > dtBookingDate(1).Value Then
        errMessage = errMessage & "- Booking date range" & vbCrLf
    End If
    If Len(errMessage) > 0 Then
        errMessage = "Please check the following error:" & vbCrLf & vbCrLf & errMessage
        Call MsgBox(errMessage, vbExclamation, GetAppTitle)
        Exit Sub
    End If
    
    pckg_id = ""
    For i = 2 To grdPackage.Rows - 1
        pckg_id = pckg_id & grdPackage.TextMatrix(i, 1) & ","
    Next i
    If Len(pckg_id) = 0 Then pckg_id = "0,"
    pckg_id = Left(pckg_id, Len(pckg_id) - 1)
    If pckg_id <> "0" Then
        brand_id = "0"
        pckg_type = "0"
        tour_market_id = "0"
        tour_classification_id = "0"
    Else
        brand_id = GetListItems(lstBrand)
        pckg_type = GetListItems(lstPackageType)
        tour_market_id = GetListItems(lstTourMarket)
        tour_classification_id = GetListItems(lstTourClass)
    End If
    customer_type = GetListItems(lstCustomerType)
    customer_market = GetListItems(lstCustomerMarket)
    booking_office = GetListItems(lstOffice)
    booking_department = GetListItems(lstDepartment)

    If gMODIFY Then
        txtSQL$ = "UPDATE EDOCS SET " & _
                  "[document] = '" & FixQuote(txtDocument.Text) & "'," & _
                  "[description] = '" & FixQuote(txtDescr.Text) & "'," & _
                  "[brand_id] = '" & FixQuote(brand_id) & "'," & _
                  "[pckg_type] = '" & FixQuote(pckg_type) & "'," & _
                  "[tour_market_id] = '" & FixQuote(tour_market_id) & "'," & _
                  "[tour_classification_id] = '" & FixQuote(tour_classification_id) & "'," & _
                  "[tour_classification_id_exclude] = ''," & _
                  "[customer_type] = '" & FixQuote(customer_type) & "'," & _
                  "[customer_market] = '" & FixQuote(customer_market) & "'," & _
                  "[booking_office] = '" & FixQuote(booking_office) & "'," & _
                  "[booking_department] = '" & FixQuote(booking_department) & "'," & _
                  "[supplier_id] = '" & FixQuote(txtSupplierId.Text) & "'," & _
                  "[club_id] = " & chkClubNo.Value & "," & _
                  "[internal] = " & chkInternal.Value & "," & _
                  "[travel_trade] = " & chkTrade.Value & "," & _
                  "[start_date] = '" & FixQuote(dtPackageDate(0).Value) & "'," & _
                  "[end_date] = '" & FixQuote(dtPackageDate(1).Value) & "'," & _
                  "[booking_start_date] = '" & FixQuote(dtBookingDate(0).Value) & "'," & _
                  "[booking_end_date] = '" & FixQuote(dtBookingDate(1).Value) & "'," & _
                  "[pckg_id] = '" & FixQuote(pckg_id) & "'" & _
                  " WHERE [document_id] = " & Me.Tag
    Else
        txtSQL$ = "INSERT INTO EDOCS([document],[description],[brand_id],[pckg_type],[tour_market_id],[tour_classification_id],[tour_classification_id_exclude],[customer_type]" & _
                  ",[customer_market],[booking_office],[booking_department],[supplier_id],[club_id],[internal],[travel_trade],[start_date],[end_date],[booking_start_date],[booking_end_date],[pckg_id])" & _
                  " VALUES (" & _
                  "'" & FixQuote(txtDocument.Text) & "'," & _
                  "'" & FixQuote(txtDescr.Text) & "'," & _
                  "'" & FixQuote(brand_id) & "'," & _
                  "'" & FixQuote(pckg_type) & "'," & _
                  "'" & FixQuote(tour_market_id) & "'," & _
                  "'" & FixQuote(tour_classification_id) & "'," & _
                  "''," & _
                  "'" & FixQuote(customer_type) & "'," & _
                  "'" & FixQuote(customer_market) & "'," & _
                  "'" & FixQuote(booking_office) & "'," & _
                  "'" & FixQuote(booking_department) & "'," & _
                  "'" & FixQuote(txtSupplierId.Text) & "'," & _
                  "'" & FixQuote(chkClubNo.Value) & "'," & _
                  chkInternal.Value & "," & _
                  chkTrade.Value & "," & _
                  "'" & FixQuote(dtPackageDate(0).Value) & "'," & _
                  "'" & FixQuote(dtPackageDate(1).Value) & "'," & _
                  "'" & FixQuote(dtBookingDate(0).Value) & "'," & _
                  "'" & FixQuote(dtBookingDate(1).Value) & "'," & _
                  "'" & FixQuote(pckg_id) & "')"
    End If
    'MsgBox txtSQL$
    
    gDB.BeginTrans
    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
        gDB.RollbackTrans
        Exit Sub
    End If
    If gMODIFY = False Then
        FileCopy txtFileName.Text, eDocsPath & txtDocument
    End If
    gDB.CommitTrans
            
    If save_flag = False Then
        Call MsgBox("Your data has been successfully Saved.", vbExclamation, GetAppTitle)
    Else
        save_flag = False
    End If
    gCHANGE = True
    
    Unload Me

End Sub

Private Sub cmbPackage_KeyPress(KeyAscii As Integer)
Dim txtSQL$

    If KeyAscii = 13 Then
        If cmbPackage.ListIndex >= 0 Then Exit Sub
        If Len(Trim$(cmbPackage.Text)) <= 0 Then Exit Sub
        txtSQL$ = "SELECT package_id, '(' + convert(varchar(6), package_id) + ') ' + pckg_description FROM dbo.package_header (nolock) WHERE pckg_description LIKE '" & Trim$(FixQuote(cmbPackage.Text)) & "%' AND status1 <> 'C' AND pckg_type <> 1 ORDER BY pckg_description"
        Call LoadBox_wText(cmbPackage, txtSQL$, 1, vALL)
    End If

End Sub

Private Sub cmbPackage_LostFocus()
Dim txtSQL$

    If cmbPackage.ListIndex >= 0 Then Exit Sub
    If Len(Trim$(cmbPackage.Text)) <= 0 Then Exit Sub
    txtSQL$ = "SELECT package_id, '(' + convert(varchar(6), package_id) + ') ' + pckg_description FROM dbo.package_header (nolock) WHERE pckg_description LIKE '" & Trim$(FixQuote(cmbPackage.Text)) & "%' AND status1 <> 'C' AND pckg_type <> 1 ORDER BY pckg_description"
    Call LoadBox_wText(cmbPackage, txtSQL$, 1, vALL)
End Sub

Private Sub cmdPackage_Click(Index As Integer)
Dim i As Integer

    Select Case Index
    Case 0:     'Add
        If cmbPackage.ItemData(cmbPackage.ListIndex) > 0 Then
            For i = 2 To grdPackage.Rows - 1
                If grdPackage.TextMatrix(i, 1) = cmbPackage.ItemData(cmbPackage.ListIndex) Then
                    Call MsgBox("Package is already selected in the list.", vbInformation, GetAppTitle)
                    Exit Sub
                End If
            Next i
            grdPackage.AddItem ("" & vbTab & cmbPackage.ItemData(cmbPackage.ListIndex) & vbTab & Trim(Right(cmbPackage.List(cmbPackage.ListIndex), Len(cmbPackage.List(cmbPackage.ListIndex)) - InStr(cmbPackage.List(cmbPackage.ListIndex), ")"))) & vbTab & "")
        End If
    Case 1:     'Remove
        'pgh - Remove in reverse so we don't muck up the row numbers
        For i = Max(grdPackage.row, grdPackage.rowsel) To Min(grdPackage.row, grdPackage.rowsel) Step -1
            grdPackage.row = i
            If grdPackage.row > grdPackage.FixedRows Then
                grdPackage.RemoveItem (grdPackage.row)
            End If
        Next i
    End Select
End Sub

Private Sub Form_Activate()

    Dim i As Integer
    Dim x As Integer
    Dim array_split() As String
    Dim aryPackage() As String
    Dim txtSQL$
    
    If Loading Then
        If gMODIFY Then
            btnBrowse.enabled = False
            btnPreview.enabled = True
            save_flag = False
            txtSQL$ = "SELECT * FROM eDocs (nolock) WHERE [document_id] = " & Me.Tag
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                txtDocument.Text = RECSET(0)("document")
                txtFileName.Text = eDocsPath & RECSET(0)("document")
                txtDescr.Text = RECSET(0)("description")
                dtPackageDate(0).Value = RECSET(0)("start_date")
                dtPackageDate(1).Value = RECSET(0)("end_date")
                chkInternal.Value = RECSET(0)("internal")
                chkTrade.Value = RECSET(0)("travel_trade")
                dtBookingDate(0).Value = RECSET(0)("booking_start_date")
                dtBookingDate(1).Value = RECSET(0)("booking_end_date")
                txtSupplierId.Text = RECSET(0)("supplier_id")
                chkClubNo.Value = RECSET(0)("club_id")
                docu.Brand = RECSET(0)("brand_id")
                docu.TourMarket = RECSET(0)("tour_market_id")
                docu.PackageType = RECSET(0)("pckg_type")
                docu.TourClass = RECSET(0)("tour_classification_id")
                docu.CustomerType = RECSET(0)("customer_type")
                docu.CustomerMarket = RECSET(0)("customer_market")
                docu.Office = RECSET(0)("booking_office")
                docu.Department = RECSET(0)("booking_department")
                docu.Package = RECSET(0)("pckg_id")
                Call txtDescr_KeyUp(0, 0)
            End If
            ' Load package frame
            cmbPackage.clear
            cmbPackage.AddItem vALL, 0
            cmbPackage.ItemData(0) = 0
            cmbPackage.ListIndex = 0
            
            If InStr(docu.Package, ",") > 0 Then
                aryPackage = Split(docu.Package, ",")
            Else
                ReDim aryPackage(0)
                aryPackage(0) = docu.Package
            End If
            For i = LBound(aryPackage) To UBound(aryPackage)
                If Val(aryPackage(i)) > 0 Then
                    grdPackage.AddItem ("" & vbTab & Val(aryPackage(i)) & vbTab & "" & vbTab & "")
                    txtSQL$ = "SELECT pckg_description FROM dbo.package_header (nolock) WHERE package_id = " & Val(aryPackage(i))
                    If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                        grdPackage.TextMatrix(grdPackage.Rows - 1, 2) = RECSET(1)("pckg_description")
                    End If
                End If
            Next i
            ' end
        Else
            cmbPackage.AddItem vALL, 0
            cmbPackage.ItemData(0) = 0
            cmbPackage.ListIndex = 0
            
            docu.Brand = "0"
            docu.TourMarket = "0"
            docu.PackageType = "0"
            docu.TourClass = "0"
            docu.CustomerType = "0"
            docu.CustomerMarket = "0"
            docu.Office = "0"
            docu.Department = "0"
            docu.Package = "0"
        End If
        Call SelectListItems(lstBrand, docu.Brand)
        Call SelectListItems(lstTourMarket, docu.TourMarket)
        Call SelectListItems(lstPackageType, docu.PackageType)
        Call SelectListItems(lstTourClass, docu.TourClass)
        Call SelectListItems(lstCustomerType, docu.CustomerType)
        Call SelectListItems(lstCustomerMarket, docu.CustomerMarket)
        Call SelectListItems(lstOffice, docu.Office)
        Call SelectListItems(lstDepartment, docu.Department)
        Loading = False
    End If

End Sub

Private Sub Form_Load()
    
    Dim txtSQL$
    
    'TODO: Get path from ini file
    eDocsPath = gDBDirEDoc(gDBIdx)
        
    Set Callfrm = Screen.ActiveForm
    Loading = True
    
    fraInvoice(0).ZOrder 0
        
    'Load Brand
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'BRAND TYPE' AND id > 0 ORDER BY description"
    Call LoadBox_wText(lstBrand, txtSQL$, 0, vALL)
         
    'Load Package Type
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'PACKAGE TYPE' AND id > 0 ORDER BY description"
    Call LoadBox_wText(lstPackageType, txtSQL$, 0, vALL)
    
    'Load Tour Market
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'TOUR MARKET TYPE' AND id > 0  ORDER BY description"
    Call LoadBox_wText(lstTourMarket, txtSQL$, 0, vALL)
        
    'Load Tour Classification & Exclude
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'TOUR CLASSIFICATION TYPE' AND id > 0 ORDER BY description"
    Call LoadBox_wText(lstTourClass, txtSQL$, 0, vALL)
 
    'Load Customer Types
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'CUSTOMER' AND id > 0 ORDER BY description"
    Call LoadBox_wText(lstCustomerType, txtSQL$, 0, vALL)
    
    'Load Customer Markets
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'CUSTOMER MARKET' AND id > 0 ORDER BY description"
    Call LoadBox_wText(lstCustomerMarket, txtSQL$, 0, vALL)
    
    'Load Booking Office
    txtSQL$ = "SELECT office_id, office_name FROM dbo.office (nolock) ORDER BY office_name"
    Call LoadBox_wText(lstOffice, txtSQL$, 0, vALL)
            
    'Load Booking Department
    txtSQL$ = "SELECT department_id, department FROM dbo.department (nolock) WHERE office_id IN (" & GetListItems(lstOffice) & ") ORDER BY department"
    Call LoadBox_wText(lstDepartment, txtSQL$, 0, vALL)
        
    ' Reset Grid
    grdPackage.Cols = 3
    grdPackage.Rows = 2
    grdPackage.ColWidth(0) = 0
    grdPackage.ColWidth(1) = 1000
    grdPackage.ColWidth(2) = 7500
    grdPackage.RowHeight(1) = 0    'Always need one non fixed row in grid
    Call CLEARGrid(grdPackage, "ID" & vbTab & "Package Name")
        
    Call InitForm(Me)

End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Function BuildDependencyQuery(lstParent As ListBox, strFieldName As String) As String
Dim strValues As String

    BuildDependencyQuery = ""
    strValues = GetListItems(lstParent)
    If Len(strValues) = 0 Then
        BuildDependencyQuery = " AND " & strFieldName & " IN ('')"
    ElseIf strValues <> "0" Then
        BuildDependencyQuery = " AND " & strFieldName & " IN (" & strValues & ")"
    End If
End Function

Private Sub CheckDependencies(lstParent As ListBox)
Dim txtSQL$
Dim strValues As String
Dim lstDependant As ListBox

    If Not Loading Then
        Select Case lstParent.Name

                                   
        Case "lstBrand":
            Set lstDependant = lstTourMarket
            txtSQL$ = "SELECT DISTINCT tour_market_id, TourMarket FROM dbo.vw_ProductGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND tour_market_id <> 0" & _
                BuildDependencyQuery(lstBrand, "brand_id") & _
                " ORDER BY TourMarket"
        
        Case "lstTourMarket":
            Set lstDependant = lstPackageType
            txtSQL$ = "SELECT DISTINCT pckg_type, PackageType FROM dbo.vw_ProductGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND pckg_type <> 0" & _
                BuildDependencyQuery(lstBrand, "brand_id") & _
                BuildDependencyQuery(lstTourMarket, "tour_market_id") & _
                " ORDER BY PackageType"
        
        Case "lstPackageType":
            Set lstDependant = lstTourClass
            txtSQL$ = "SELECT DISTINCT tour_classification_id, TourClass FROM dbo.vw_ProductGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND tour_classification_id <> 0" & _
                BuildDependencyQuery(lstBrand, "brand_id") & _
                BuildDependencyQuery(lstTourMarket, "tour_market_id") & _
                BuildDependencyQuery(lstPackageType, "pckg_type") & _
                " ORDER BY TourClass"
                
        Case "lstCustomerType":
            Set lstDependant = lstCustomerMarket
            txtSQL$ = "SELECT DISTINCT market_code, CustomerMarket FROM dbo.vw_CustomerGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND market_code <> 0" & _
                BuildDependencyQuery(lstCustomerType, "customer_code") & _
                " ORDER BY CustomerMarket"
        
        Case "lstOffice":
            Set lstDependant = lstDepartment
            txtSQL$ = BuildDependencyQuery(lstOffice, "department.office_id")
            If Len(txtSQL$) > 0 Then
                txtSQL$ = " WHERE" & mId(txtSQL$, 5)
            End If
            txtSQL$ = "SELECT department_id, office_name + ' - ' + department FROM dbo.department LEFT JOIN dbo.office ON department.office_id = office.office_id" & _
                txtSQL$ & " ORDER BY office_name, department"
                
        End Select
        
        If Not lstDependant Is Nothing Then
            Call LoadBox_wText(lstDependant, txtSQL$, 0, vALL)
            lstDependant.Selected(0) = True
            lstDependant.Refresh
            Call CheckDependencies(lstDependant)
        End If
    End If
End Sub

Private Function GetListItems(lstValues As ListBox) As String

    Dim strReturn As String
    Dim i As Integer
    strReturn = ""
    If lstValues.ListCount > 0 Then
        If lstValues.Selected(0) Then
            strReturn = "0"
        Else
            For i = 1 To lstValues.ListCount - 1
                If lstValues.Selected(i) Then
                    strReturn = strReturn & lstValues.ItemData(i) & ","
                End If
            Next i
            If Len(strReturn) > 0 Then
                strReturn = Left(strReturn, Len(strReturn) - 1)
            Else
                strReturn = "0"
            End If
        End If
    End If
    GetListItems = strReturn
    
End Function

Private Sub SelectListItems(lstValues As ListBox, strItems As String)

    Dim i As Integer, j As Integer
    Dim aryItems() As String
    If Len(strItems) > 0 And lstValues.ListCount > 0 Then
        If strItems = "0" Then
            lstValues.Selected(0) = True
        Else
            Loading = True
            lstValues.Selected(0) = False
            aryItems = Split(strItems, ",")
            For i = 1 To lstValues.ListCount - 1
                lstValues.Selected(i) = False
                For j = 0 To UBound(aryItems)
                    If lstValues.ItemData(i) = aryItems(j) Then
                        lstValues.Selected(i) = True
                        Exit For
                    End If
                Next j
            Next i
            Loading = False
        End If
    End If
    Call CheckDependencies(lstValues)
    
End Sub

Private Sub ToggleSelectAll(lstValues As ListBox)

    Dim i As Integer
    If Not Loading Then
        Loading = True
        If lstValues.ListIndex = 0 Then
            For i = 1 To lstValues.ListCount - 1
                lstValues.Selected(i) = lstValues.Selected(0)
            Next i
            lstValues.ListIndex = 0
        Else
            lstValues.Selected(0) = False
        End If
        Loading = False
    End If
    lstValues.Refresh
    Call CheckDependencies(lstValues)
    
End Sub

Private Function FileExist(fileName) As Boolean

    FileExist = (Dir$(fileName) <> "")
    
End Function

Private Sub txtDescr_KeyUp(KeyCode As Integer, Shift As Integer)
     lblCharCount.Caption = (txtDescr.MaxLength - Len(txtDescr.Text)) & " character(s) remaining."
End Sub
