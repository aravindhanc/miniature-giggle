VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAddComm 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Commission"
   ClientHeight    =   6300
   ClientLeft      =   720
   ClientTop       =   810
   ClientWidth     =   9720
   Icon            =   "frmAddComm.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6300
   ScaleWidth      =   9720
   ShowInTaskbar   =   0   'False
   Begin VB.ComboBox cmbSalesSource 
      Height          =   315
      Left            =   1560
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   840
      Width           =   4215
   End
   Begin VB.ComboBox cmbComType 
      Enabled         =   0   'False
      Height          =   315
      Left            =   1560
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   120
      Width           =   4215
   End
   Begin VB.Frame fme 
      Caption         =   "Only select options under packages/contracts (BUT NOT BOTH)"
      Height          =   2295
      Index           =   2
      Left            =   120
      TabIndex        =   31
      Top             =   3120
      Width           =   9495
      Begin VB.Frame fme 
         Caption         =   "Contracts"
         Height          =   1815
         Index           =   1
         Left            =   4800
         TabIndex        =   37
         Top             =   360
         Width           =   4575
         Begin VB.TextBox txtContract 
            BackColor       =   &H00C0C0C0&
            Height          =   255
            Left            =   120
            Locked          =   -1  'True
            ScrollBars      =   1  'Horizontal
            TabIndex        =   16
            Top             =   1440
            Width           =   3975
         End
         Begin VB.CommandButton cmdContract 
            Caption         =   "..."
            Height          =   255
            Left            =   4200
            Style           =   1  'Graphical
            TabIndex        =   17
            Top             =   1440
            Width           =   255
         End
         Begin VB.ComboBox cmbMiscType 
            Height          =   315
            Left            =   1080
            Style           =   2  'Dropdown List
            TabIndex        =   15
            Top             =   720
            Width           =   2775
         End
         Begin VB.ComboBox cmbContract 
            Height          =   315
            Left            =   1080
            Style           =   2  'Dropdown List
            TabIndex        =   14
            Top             =   360
            Width           =   2775
         End
         Begin VB.Label lbl 
            Appearance      =   0  'Flat
            Caption         =   "Specific Contract:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   41
            Top             =   1200
            Width           =   1335
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Misc. Type: "
            Height          =   255
            Index           =   12
            Left            =   120
            TabIndex        =   39
            Top             =   780
            Width           =   855
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Contract:"
            Height          =   255
            Index           =   3
            Left            =   240
            TabIndex        =   38
            Top             =   420
            Width           =   735
         End
      End
      Begin VB.Frame fme 
         Caption         =   "Packages"
         Height          =   1815
         Index           =   0
         Left            =   120
         TabIndex        =   32
         Top             =   360
         Width           =   4575
         Begin VB.ComboBox cmbPackType 
            Height          =   315
            Left            =   1560
            Style           =   2  'Dropdown List
            TabIndex        =   11
            Top             =   600
            Width           =   2895
         End
         Begin VB.ComboBox cmbBrandType 
            Height          =   315
            Left            =   1560
            Style           =   2  'Dropdown List
            TabIndex        =   10
            Top             =   240
            Width           =   2895
         End
         Begin VB.ComboBox cmbTourMarket 
            Height          =   315
            Left            =   1560
            Style           =   2  'Dropdown List
            TabIndex        =   12
            Top             =   960
            Width           =   2895
         End
         Begin VB.ComboBox cmbTourClass 
            Height          =   315
            Left            =   1560
            Style           =   2  'Dropdown List
            TabIndex        =   13
            Top             =   1320
            Width           =   2895
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Package T&ype: "
            Height          =   255
            Index           =   9
            Left            =   240
            TabIndex        =   36
            Top             =   660
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Brand:"
            Height          =   255
            Index           =   8
            Left            =   600
            TabIndex        =   35
            Top             =   300
            Width           =   855
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Tour Market:"
            Height          =   255
            Index           =   10
            Left            =   240
            TabIndex        =   34
            Top             =   1020
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Tour Classification:"
            Height          =   255
            Index           =   11
            Left            =   120
            TabIndex        =   33
            Top             =   1380
            Width           =   1335
         End
      End
   End
   Begin VB.ComboBox cmbCustType 
      Height          =   315
      Left            =   1560
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   1560
      Width           =   4215
   End
   Begin VB.Frame fra 
      Caption         =   "&Departure Dates:"
      Height          =   1095
      Index           =   1
      Left            =   3120
      TabIndex        =   25
      Top             =   1920
      Width           =   2655
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   315
         Index           =   3
         Left            =   1200
         TabIndex        =   9
         Top             =   600
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "dd MMM yyyy"
         Format          =   16056323
         CurrentDate     =   55153
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   315
         Index           =   2
         Left            =   1200
         TabIndex        =   8
         Top             =   240
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "dd MMM yyyy"
         Format          =   16056323
         CurrentDate     =   37139
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Begin Date: "
         Height          =   255
         Index           =   14
         Left            =   120
         TabIndex        =   26
         Top             =   300
         Width           =   975
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "End Date: "
         Height          =   255
         Index           =   13
         Left            =   240
         TabIndex        =   27
         Top             =   660
         Width           =   855
      End
   End
   Begin VB.Frame fra 
      Caption         =   "Reservation Dates:"
      Height          =   1095
      Index           =   0
      Left            =   120
      TabIndex        =   22
      Top             =   1920
      Width           =   2775
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   315
         Index           =   0
         Left            =   1200
         TabIndex        =   6
         Top             =   240
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "dd MMM yyyy"
         Format          =   16056323
         CurrentDate     =   37139
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   315
         Index           =   1
         Left            =   1200
         TabIndex        =   7
         Top             =   600
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "dd MMM yyyy"
         Format          =   16056323
         CurrentDate     =   55153
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "End Date: "
         Height          =   255
         Index           =   6
         Left            =   240
         TabIndex        =   24
         Top             =   660
         Width           =   855
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Begin Date: "
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   23
         Top             =   300
         Width           =   975
      End
   End
   Begin VB.TextBox txt 
      Height          =   315
      Left            =   1560
      TabIndex        =   18
      Top             =   5880
      Width           =   1095
   End
   Begin VB.ComboBox cmbCustMarket 
      Height          =   315
      Left            =   1560
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   1200
      Width           =   4215
   End
   Begin VB.ComboBox cmbComp 
      Height          =   315
      Left            =   1560
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   480
      Width           =   4215
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Cancel"
      Height          =   375
      Index           =   1
      Left            =   8280
      TabIndex        =   20
      Top             =   5760
      Width           =   1095
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Save"
      Height          =   375
      Index           =   0
      Left            =   6600
      TabIndex        =   19
      Top             =   5760
      Width           =   1095
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Sales Source :"
      Height          =   255
      Index           =   15
      Left            =   360
      TabIndex        =   42
      Top             =   870
      Width           =   1095
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Commission Type: "
      Height          =   255
      Index           =   4
      Left            =   120
      TabIndex        =   40
      Top             =   150
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Customer Type:"
      Height          =   255
      Index           =   7
      Left            =   240
      TabIndex        =   30
      Top             =   1590
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "Enter Percentage Value (Eg. 10)"
      ForeColor       =   &H000000FF&
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   29
      Top             =   5520
      Width           =   2415
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Commission Rate: "
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   28
      Top             =   5910
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Customer Market: "
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   21
      Top             =   1230
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Company: "
      Height          =   255
      Index           =   1
      Left            =   600
      TabIndex        =   5
      Top             =   510
      Width           =   855
   End
End
Attribute VB_Name = "frmAddComm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Boolean

Private Sub btnsel_Click(Index As Integer)

Dim iComp               As Integer
Dim iCustType           As Integer
Dim iCustMarket         As Integer
Dim iBrandType          As Integer
Dim iPackType           As Integer
Dim iTourMarket         As Integer
Dim iTourClass          As Integer
Dim iContractType       As Integer
Dim iMiscType           As Integer
Dim iSalesSourceType    As Integer
Dim txtSQL$

    Select Case Index
    Case 0: 'save
        If IsNumeric(Trim$(txt.Text)) = False Or Val(Trim$(txt.Text)) < 0 Or Val(Trim$(txt.Text)) > 99 Then
            MsgBox "Invalid commission rate", vbOKOnly, GetAppTitle
            txt.SetFocus
            Exit Sub
        End If
        'Validate Booking Dates
        If dtPick(0).Value > dtPick(1).Value Then
            MsgBox "Please check Reservation date range", vbOKOnly, GetAppTitle
            dtPick(0).SetFocus
            Exit Sub
        End If
        'Validate Departure Dates
        If dtPick(2).Value > dtPick(3).Value Then
            MsgBox "Please check Departure date range", vbOKOnly, GetAppTitle
            dtPick(2).SetFocus
            Exit Sub
        End If
        
        'Validate Company
        If Trim$(cmbComp.Text) = vALL Then
            iComp = 0
        Else
            iComp = cmbComp.ItemData(cmbComp.ListIndex)
        End If
       
        'Validate Sales Source
        If Trim$(cmbSalesSource.Text) = vALL Then
            iSalesSourceType = 0
        Else
            iSalesSourceType = cmbSalesSource.ItemData(cmbSalesSource.ListIndex)
        End If
       
        'Validate Customer Market
        If Trim$(cmbCustMarket.Text) = vALL Then
            iCustMarket = 0
        Else
            iCustMarket = cmbCustMarket.ItemData(cmbCustMarket.ListIndex)
        End If
        
        'Validate Customer Type
        If Trim$(cmbCustType.Text) = vALL Then
            iCustType = 0
        Else
            iCustType = cmbCustType.ItemData(cmbCustType.ListIndex)
        End If
        
        'Validate Brand Type
        If Trim$(cmbBrandType.Text) = vALL Then
            iBrandType = 0
        Else
            iBrandType = cmbBrandType.ItemData(cmbBrandType.ListIndex)
        End If
    
        'Validate Package Type
        If Trim$(cmbPackType.Text) = vALL Then
            iPackType = 0
        Else
            iPackType = cmbPackType.ItemData(cmbPackType.ListIndex)
        End If
      
        'Validate Tour Market Type
        If Trim$(cmbTourMarket.Text) = vALL Then
            iTourMarket = 0
        Else
            iTourMarket = cmbTourMarket.ItemData(cmbTourMarket.ListIndex)
        End If
        
        'Validate Tour Classification Type
        If Trim$(cmbTourClass.Text) = vALL Then
            iTourClass = 0
        Else
            iTourClass = cmbTourClass.ItemData(cmbTourClass.ListIndex)
        End If
        'Validate Contract Type
        If Trim$(cmbContract.Text) = vALL Then
            iContractType = 0
        Else
            iContractType = cmbContract.ItemData(cmbContract.ListIndex)
        End If
        
        'Validate Miscellaneous Type
        If Trim$(cmbMiscType.Text) = vALL Then
            iMiscType = 0
        Else
            iMiscType = cmbMiscType.ItemData(cmbMiscType.ListIndex)
        End If
        
        'Validation - if package options are set then contract options cannot also be set (and vice versa)
        If (iBrandType <> 0 Or iPackType <> 0 Or iTourMarket <> 0 Or iTourClass <> 0) And (iContractType <> 0 Or iMiscType <> 0 Or Val(cmdContract.Tag) <> 0) Then
            MsgBox "Only options for either Packages/Contracts may be selected and NOT both", vbOKOnly, GetAppTitle
            Exit Sub
        End If
        
        'Validation - if a specific contract is selected then the other contract options must be left blank
        If Val(cmdContract.Tag) <> 0 And (iContractType <> 0 Or iMiscType <> 0) Then
            MsgBox "Either select a specific contract or a contract type - NOT BOTH", vbOKOnly, GetAppTitle
            Exit Sub
        End If
        
        'Add Mode
        If frmAddComm.Tag = "A" Then
            txtSQL$ = "INSERT INTO commission(commission_code, company_code, customer_market, customer_type, "
            txtSQL$ = txtSQL$ & " brand_id, pckg_type, tour_market_id, tour_classification_id, service_type, misc_type, "
            txtSQL$ = txtSQL$ & " book_begin_date, book_end_date, depart_begin_date, depart_end_date, sales_source, contract_id, commission)"
            txtSQL$ = txtSQL$ & " VALUES ("
            txtSQL$ = txtSQL$ & cmbComType.ItemData(cmbComType.ListIndex) & ", " & iComp & ", " & iCustMarket & ", " & iCustType & ", "
            txtSQL$ = txtSQL$ & iBrandType & ", " & iPackType & ", " & iTourMarket & ", " & iTourClass & ", " & iContractType & ", " & iMiscType & ", "
            txtSQL$ = txtSQL$ & "'" & Format(dtPick(0).Value, gDateFmt) & "', '" & Format(dtPick(1).Value, gDateFmt) & "',"
            txtSQL$ = txtSQL$ & " '" & Format(dtPick(2).Value, gDateFmt) & "', '" & Format(dtPick(3).Value, gDateFmt) & "', " & iSalesSourceType & ", " & Val(cmdContract.Tag) & ", " & Trim$(txt.Text) / 100 & ")"
        Else    'Modify Mode
            txtSQL$ = "UPDATE commission SET commission_code = " & cmbComType.ItemData(cmbComType.ListIndex) & ","
            txtSQL$ = txtSQL$ & " company_code = " & iComp & ", customer_market = " & iCustMarket & ", customer_type = " & iCustType & ","
            txtSQL$ = txtSQL$ & " brand_id = " & iBrandType & ", pckg_type = " & iPackType & ", tour_market_id = " & iTourMarket & ", tour_classification_id = " & iTourClass & ","
            txtSQL$ = txtSQL$ & " service_type = " & iContractType & ", misc_type = " & iMiscType & ","
            txtSQL$ = txtSQL$ & " book_begin_date = '" & Format(dtPick(0).Value, gDateFmt) & "', book_end_date = '" & Format(dtPick(1).Value, gDateFmt) & "',"
            txtSQL$ = txtSQL$ & " depart_begin_date = '" & Format(dtPick(2).Value, gDateFmt) & "', depart_end_date = '" & Format(dtPick(3).Value, gDateFmt) & "', contract_id = " & Val(cmdContract.Tag) & ", "
            txtSQL$ = txtSQL$ & " sales_source = " & iSalesSourceType & ", "
            txtSQL$ = txtSQL$ & " commission = " & Trim$(txt.Text) / 100 & ""
            txtSQL$ = txtSQL$ & " WHERE commission_code = " & cmbComType.Tag & " AND company_code = " & cmbComp.Tag & " And customer_market = " & cmbCustMarket.Tag & " And customer_type = " & cmbCustType.Tag & ""
            txtSQL$ = txtSQL$ & " AND brand_id = " & cmbBrandType.Tag & " AND pckg_type = " & cmbPackType.Tag & " AND tour_market_id = " & cmbTourMarket.Tag & " AND tour_classification_id = " & cmbTourClass.Tag
            txtSQL$ = txtSQL$ & " AND service_type = " & cmbContract.Tag & " AND misc_type = " & cmbMiscType.Tag
            txtSQL$ = txtSQL$ & " AND book_begin_date = CONVERT(datetime,'" & dtPick(0).Tag & "') AND book_end_date = CONVERT(datetime,'" & dtPick(1).Tag & "')"
            txtSQL$ = txtSQL$ & " AND depart_begin_date = CONVERT(datetime,'" & dtPick(2).Tag & "') AND depart_end_date = CONVERT(datetime,'" & dtPick(3).Tag & "')"
            txtSQL$ = txtSQL$ & " AND contract_id = " & txtContract.Tag & " AND sales_source = '" & cmbSalesSource.Tag & "'"
        End If
        
        If ATTEMPT(0, TRANSACTION, txtSQL$, True) > 0 Then
            MsgBox "You data has been successfully saved", vbOKOnly, GetAppTitle
        End If
    
    Case 1: 'cancel

    End Select
    
    Unload Me
End Sub

Private Sub cmbContract_Click()
    
    If Loading Then Exit Sub
    'Reset miscellaneous contract types
    If cmbContract.ItemData(cmbContract.ListIndex) <> 5 Then
        cmbMiscType.ListIndex = 0
    End If
    
End Sub

Private Sub cmbMiscType_Click()
    'Reset miscellaneous contract types
    If cmbContract.ItemData(cmbContract.ListIndex) <> 5 Then
        cmbMiscType.ListIndex = 0
    End If

End Sub

Private Sub cmdContract_Click()

    LoadVBForm frmAddLay2
    gCHANGEITEM = False
    frmAddLay2.Show vbModal
    If gCHANGEITEM Then
        cmdContract.Tag = frmAddLay2.grdCnt.RowData(frmAddLay2.grdCnt.row)
        txtContract.Text = "(" & cmdContract.Tag & ") " & frmAddLay2.grdCnt.TextMatrix(frmAddLay2.grdCnt.row, 2)
    Else
        cmdContract.Tag = 0
        txtContract.Text = ""
    End If

End Sub

Private Sub Form_Activate()
    Dim i As Integer
    
    'Modify Mode
    If frmAddComm.Tag = "M" Then
        Call ChooseItem(cmbComType, Val(cmbComType.Tag))
        Call ChooseItem(cmbComp, cmbComp.Tag)
        Call ChooseItem(cmbSalesSource, cmbSalesSource.Tag)
        Call ChooseItem(cmbCustMarket, cmbCustMarket.Tag)
        Call ChooseItem(cmbCustType, cmbCustType.Tag)
        Call ChooseItem(cmbBrandType, cmbBrandType.Tag)
        Call ChooseItem(cmbPackType, cmbPackType.Tag)
        Call ChooseItem(cmbTourMarket, cmbTourMarket.Tag)
        Call ChooseItem(cmbTourClass, cmbTourClass.Tag)
        Call ChooseItem(cmbContract, Val(cmbContract.Tag))
        Call ChooseItem(cmbMiscType, Val(cmbMiscType.Tag))
        'Set Date Pickers
        For i = 0 To 3
            dtPick(i).Value = dtPick(i).Tag
        Next
    Else  'Add Mode
        Call ChooseItem(cmbComType, Val(cmbComType.Tag))
        'Set Date Pickers
        dtPick(0).Value = Now
        dtPick(2).Value = Now
    End If
    
    txt.Text = txt.Tag
    'Loading = False
End Sub

Private Sub Form_Load()
Dim txtSQL$
    
    Loading = True
  
    'Load Commission Type
    txtSQL$ = "SELECT id, description FROM lookup WHERE id > 0 AND type = 'COMMISSION TYPE' ORDER BY description"
    Call LoadBox(cmbComType, txtSQL$, 0)
    
    'Load Companies
    txtSQL$ = "SELECT company_code, company_name FROM company ORDER BY company_name"
    Call LoadBox_wText(cmbComp, txtSQL$, 0, vALL)
 
    'Load Sales Source Types
    txtSQL$ = "SELECT id, description FROM lookup WHERE id not in (0, 2) AND type = 'WEB STATUS' ORDER BY description"
    Call LoadBox_wText(cmbSalesSource, txtSQL$, 0, vALL)
 
    'Load Customer Markets
    txtSQL$ = "SELECT id, description FROM lookup WHERE id > 0 AND type = 'CUSTOMER MARKET' ORDER BY description"
    Call LoadBox_wText(cmbCustMarket, txtSQL$, 0, vALL)
    
    'Load Customer Types (except individual)
    txtSQL$ = "SELECT id, description FROM lookup WHERE id > 1 AND type = 'CUSTOMER' ORDER BY description"
    Call LoadBox_wText(cmbCustType, txtSQL$, 0, vALL)
    
    'Load Package Brands
    txtSQL$ = "SELECT id, description FROM lookup WHERE id > 0 And type = 'BRAND TYPE' ORDER BY description"
    Call LoadBox_wText(cmbBrandType, txtSQL$, 0, vALL)
    
    'Load Package Types (except sub-packages)
    txtSQL$ = "SELECT id, description FROM lookup WHERE id > 1 And type = 'PACKAGE TYPE' ORDER BY description"
    Call LoadBox_wText(cmbPackType, txtSQL$, 0, vALL)
    
    'Load Package Tour Market Types
    txtSQL$ = "SELECT id, description FROM lookup WHERE id > 0 And type = 'TOUR MARKET TYPE' ORDER BY description"
    Call LoadBox_wText(cmbTourMarket, txtSQL$, 0, vALL)
    
    'Load Package Tour Classification Types
    txtSQL$ = "SELECT id, description FROM lookup WHERE id > 0 And type = 'TOUR CLASSIFICATION TYPE' ORDER BY description"
    Call LoadBox_wText(cmbTourClass, txtSQL$, 0, vALL)
    
    'Load Contract Types
    txtSQL$ = "SELECT id, description FROM lookup WHERE id NOT IN (0, 3, 6, 11) AND type = 'CONTRACT TYPE' ORDER BY description"
    Call LoadBox_wText(cmbContract, txtSQL$, 0, vALL)
    
    'Load Miscellaneous Contract Types
    txtSQL$ = "SELECT id, description FROM lookup WHERE id > 0 AND type = 'MISC CATEGORY' ORDER BY description"
    Call LoadBox_wText(cmbMiscType, txtSQL$, 0, vALL)
    Loading = False
    
End Sub
