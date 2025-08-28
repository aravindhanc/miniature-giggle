VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmQantasLoyaltyModify 
   Caption         =   "Qantas Loyalty Calculation Rule"
   ClientHeight    =   8700
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   10485
   LinkTopic       =   "Form1"
   ScaleHeight     =   8700
   ScaleWidth      =   10485
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraCustomer 
      Caption         =   "Customer"
      Height          =   4215
      Left            =   360
      TabIndex        =   51
      Top             =   3480
      Width           =   9735
      Begin VB.ComboBox cmbCustomer 
         Height          =   315
         Left            =   120
         TabIndex        =   55
         Top             =   240
         Width           =   6630
      End
      Begin VB.CommandButton cmdCustomer 
         Caption         =   "Add"
         Height          =   315
         Index           =   0
         Left            =   7560
         TabIndex        =   53
         Top             =   240
         Width           =   885
      End
      Begin VB.CommandButton cmdCustomer 
         Caption         =   "Delete"
         Height          =   315
         Index           =   1
         Left            =   8685
         TabIndex        =   52
         Top             =   240
         Width           =   885
      End
      Begin MSFlexGridLib.MSFlexGrid grdCustomer 
         Height          =   3360
         Left            =   120
         TabIndex        =   54
         Top             =   720
         Width           =   9480
         _ExtentX        =   16722
         _ExtentY        =   5927
         _Version        =   393216
         SelectionMode   =   1
      End
   End
   Begin VB.Frame fraCruiseType 
      Caption         =   "Cruise Type"
      Height          =   4215
      Left            =   360
      TabIndex        =   68
      Top             =   3480
      Width           =   9735
      Begin VB.ListBox lstCruiseType 
         Columns         =   2
         Height          =   3885
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   69
         Top             =   240
         Width           =   9495
      End
   End
   Begin VB.Frame fraCurrency 
      Caption         =   "Currency"
      Height          =   4215
      Left            =   360
      TabIndex        =   66
      Top             =   3480
      Width           =   9735
      Begin VB.ListBox lstCurrency 
         Columns         =   2
         Height          =   3885
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   67
         Top             =   240
         Width           =   9495
      End
   End
   Begin VB.Frame fraPromotion 
      Caption         =   "Promotion"
      Height          =   4215
      Left            =   360
      TabIndex        =   61
      Top             =   3480
      Width           =   9735
      Begin VB.CommandButton cmdPromotion 
         Caption         =   "Delete"
         Height          =   315
         Index           =   1
         Left            =   8685
         TabIndex        =   64
         Top             =   240
         Width           =   885
      End
      Begin VB.CommandButton cmdPromotion 
         Caption         =   "Add"
         Height          =   315
         Index           =   0
         Left            =   7560
         TabIndex        =   63
         Top             =   240
         Width           =   885
      End
      Begin VB.ComboBox cmbPromotion 
         Height          =   315
         Left            =   120
         TabIndex        =   62
         Top             =   240
         Width           =   6630
      End
      Begin MSFlexGridLib.MSFlexGrid grdPromotion 
         Height          =   3360
         Left            =   120
         TabIndex        =   65
         Top             =   720
         Width           =   9480
         _ExtentX        =   16722
         _ExtentY        =   5927
         _Version        =   393216
         SelectionMode   =   1
      End
   End
   Begin VB.Frame fraPromoCatTypeExcl 
      Caption         =   "Promotion Category Type (Exclusions)"
      Height          =   4215
      Left            =   360
      TabIndex        =   59
      Top             =   3480
      Width           =   9735
      Begin VB.ListBox lstPromoCatTypeExcl 
         Columns         =   2
         Height          =   3885
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   60
         Top             =   240
         Width           =   9495
      End
   End
   Begin VB.Frame fraPromoCategoryExcl 
      Caption         =   "Promotion Category (Exclusions)"
      Height          =   4215
      Left            =   360
      TabIndex        =   57
      Top             =   3480
      Width           =   9735
      Begin VB.ListBox lstPromoCategoryExcl 
         Columns         =   2
         Height          =   3885
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   58
         Top             =   240
         Width           =   9495
      End
   End
   Begin VB.TextBox txtDescription 
      Height          =   285
      Left            =   1800
      MaxLength       =   100
      TabIndex        =   1
      Top             =   240
      Width           =   8415
   End
   Begin VB.TextBox txtBonusPoints 
      Height          =   285
      Left            =   1800
      MaxLength       =   10
      TabIndex        =   4
      Top             =   1680
      Width           =   1095
   End
   Begin VB.TextBox txtCalcPoints 
      Height          =   285
      Left            =   1800
      MaxLength       =   10
      TabIndex        =   3
      Top             =   1200
      Width           =   1095
   End
   Begin VB.CheckBox chkIsActive 
      Height          =   255
      Left            =   1800
      TabIndex        =   6
      Top             =   2640
      Value           =   1  'Checked
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.Frame fraPackage 
      Caption         =   "Package"
      Height          =   4215
      Left            =   360
      TabIndex        =   46
      Top             =   3480
      Width           =   9735
      Begin VB.ComboBox cmbPackage 
         Height          =   315
         Left            =   150
         TabIndex        =   49
         Top             =   240
         Width           =   6630
      End
      Begin VB.CommandButton cmdPackage 
         Caption         =   "Delete"
         Height          =   315
         Index           =   1
         Left            =   8685
         TabIndex        =   48
         Top             =   240
         Width           =   885
      End
      Begin VB.CommandButton cmdPackage 
         Caption         =   "Add"
         Height          =   315
         Index           =   0
         Left            =   7560
         TabIndex        =   47
         Top             =   240
         Width           =   885
      End
      Begin MSFlexGridLib.MSFlexGrid grdPackage 
         Height          =   3360
         Left            =   120
         TabIndex        =   50
         Top             =   720
         Width           =   9480
         _ExtentX        =   16722
         _ExtentY        =   5927
         _Version        =   393216
         Cols            =   3
         SelectionMode   =   1
      End
   End
   Begin VB.Frame fraAgencySubType 
      Caption         =   "Agency Sub Type"
      Height          =   4215
      Left            =   360
      TabIndex        =   44
      Top             =   3480
      Width           =   9735
      Begin VB.ListBox lstAgencySubType 
         Columns         =   2
         Height          =   3885
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   45
         Top             =   240
         Width           =   9495
      End
   End
   Begin VB.Frame fraAgencyType 
      Caption         =   "Agency Type"
      Height          =   4215
      Left            =   360
      TabIndex        =   42
      Top             =   3480
      Width           =   9735
      Begin VB.ListBox lstAgencyType 
         Columns         =   2
         Height          =   3885
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   43
         Top             =   240
         Width           =   9495
      End
   End
   Begin VB.Frame fraAgencyChain 
      Caption         =   "Agency Chain"
      Height          =   4215
      Left            =   360
      TabIndex        =   40
      Top             =   3480
      Width           =   9735
      Begin VB.ListBox lstAgencyChain 
         Columns         =   2
         Height          =   3885
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   41
         Top             =   240
         Width           =   9495
      End
   End
   Begin VB.Frame fraDepartment 
      Caption         =   "Department"
      Height          =   4215
      Left            =   360
      TabIndex        =   38
      Top             =   3480
      Width           =   9735
      Begin VB.ListBox lstDepartment 
         Columns         =   2
         Height          =   3885
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   39
         Top             =   240
         Width           =   9495
      End
   End
   Begin VB.Frame fraOffice 
      Caption         =   "Office"
      Height          =   4215
      Left            =   360
      TabIndex        =   36
      Top             =   3480
      Width           =   9735
      Begin VB.ListBox lstOffice 
         Columns         =   2
         Height          =   3885
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   37
         Top             =   240
         Width           =   9495
      End
   End
   Begin VB.Frame fraCustomerMarkets 
      Caption         =   "Customer Markets"
      Height          =   4215
      Left            =   360
      TabIndex        =   34
      Top             =   3480
      Width           =   9735
      Begin VB.ListBox lstCustomerMarket 
         Columns         =   2
         Height          =   3885
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   35
         Top             =   240
         Width           =   9495
      End
   End
   Begin VB.Frame fraCustomerTypes 
      Caption         =   "Customer Types"
      Height          =   4215
      Left            =   360
      TabIndex        =   32
      Top             =   3480
      Width           =   9735
      Begin VB.ListBox lstCustomerType 
         Columns         =   2
         Height          =   3885
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   33
         Top             =   240
         Width           =   9495
      End
   End
   Begin VB.Frame fraTourClass 
      Caption         =   "Tour Class"
      Height          =   4215
      Left            =   360
      TabIndex        =   30
      Top             =   3480
      Width           =   9735
      Begin VB.ListBox lstTourClass 
         Columns         =   2
         Height          =   3885
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   31
         Top             =   240
         Width           =   9495
      End
   End
   Begin VB.Frame fraTourMarket 
      Caption         =   "Tour Market"
      Height          =   4215
      Left            =   360
      TabIndex        =   28
      Top             =   3480
      Width           =   9735
      Begin VB.ListBox lstTourMarket 
         Columns         =   2
         Height          =   3885
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   29
         Top             =   240
         Width           =   9495
      End
   End
   Begin VB.Frame fraPackageType 
      Caption         =   "Package Type"
      Height          =   4215
      Left            =   360
      TabIndex        =   26
      Top             =   3480
      Width           =   9735
      Begin VB.ListBox lstPackageType 
         Columns         =   2
         Height          =   3885
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   27
         Top             =   240
         Width           =   9495
      End
   End
   Begin VB.Frame fraBrand 
      Caption         =   "Brand"
      Height          =   4215
      Left            =   360
      TabIndex        =   24
      Top             =   3480
      Width           =   9735
      Begin VB.ListBox lstBrand 
         Columns         =   2
         Height          =   3885
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   25
         Top             =   240
         Width           =   9495
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   9000
      TabIndex        =   22
      Top             =   8160
      Width           =   1215
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "Save"
      Height          =   375
      Left            =   7560
      TabIndex        =   21
      Top             =   8160
      Width           =   1215
   End
   Begin VB.TextBox txtMinDays 
      Height          =   285
      Left            =   1800
      MaxLength       =   2
      TabIndex        =   5
      Top             =   2160
      Width           =   1095
   End
   Begin VB.Frame Frame2 
      Caption         =   "Departure Date"
      Height          =   975
      Left            =   5520
      TabIndex        =   7
      Top             =   1800
      Width           =   4695
      Begin MSComCtl2.DTPicker DTPickerDepartDateFrom 
         Height          =   375
         Left            =   840
         TabIndex        =   11
         Top             =   360
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
         _Version        =   393216
         Format          =   78118913
         CurrentDate     =   42908
      End
      Begin MSComCtl2.DTPicker DTPickerDepartDateTo 
         Height          =   375
         Left            =   2880
         TabIndex        =   12
         Top             =   360
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
         _Version        =   393216
         Format          =   78118913
         CurrentDate     =   42908
      End
      Begin VB.Label Label8 
         Caption         =   "From"
         Height          =   255
         Left            =   240
         TabIndex        =   19
         Top             =   405
         Width           =   615
      End
      Begin VB.Label Label7 
         Caption         =   "To"
         Height          =   255
         Left            =   2520
         TabIndex        =   18
         Top             =   405
         Width           =   735
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Booking Date"
      Height          =   975
      Left            =   5520
      TabIndex        =   8
      Top             =   720
      Width           =   4695
      Begin MSComCtl2.DTPicker DTPickerBookingDateTo 
         Height          =   375
         Left            =   2880
         TabIndex        =   10
         Top             =   360
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
         _Version        =   393216
         Format          =   78118913
         CurrentDate     =   42908
      End
      Begin MSComCtl2.DTPicker DTPickerBookingDateFrom 
         Height          =   375
         Left            =   840
         TabIndex        =   9
         Top             =   360
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
         _Version        =   393216
         Format          =   78118913
         CurrentDate     =   42908
      End
      Begin VB.Label Label6 
         Caption         =   "To"
         Height          =   255
         Left            =   2520
         TabIndex        =   17
         Top             =   405
         Width           =   735
      End
      Begin VB.Label Label5 
         Caption         =   "From"
         Height          =   255
         Left            =   240
         TabIndex        =   16
         Top             =   405
         Width           =   615
      End
   End
   Begin VB.ComboBox cmbCalcMethod 
      Height          =   315
      Left            =   1800
      TabIndex        =   2
      Top             =   720
      Width           =   3375
   End
   Begin MSComctlLib.TabStrip tabInvoice 
      Height          =   4935
      Left            =   100
      TabIndex        =   23
      Top             =   3000
      Width           =   10215
      _ExtentX        =   18018
      _ExtentY        =   8705
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   18
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Customer"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Customer Type"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Customer Market"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab4 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Agency Chain"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab5 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Agency Type"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab6 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Agency Sub-Type"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab7 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Package"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab8 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Brand"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab9 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Tour Market"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab10 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Package Type"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab11 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Tour Class"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab12 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Currency"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab13 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Office"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab14 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Department"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab15 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Cruise Type"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab16 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Promotion"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab17 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Promo Category (Excl)"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab18 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Promo Cat Type (Excl)"
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin VB.Label Label10 
      Alignment       =   1  'Right Justify
      Caption         =   "Is Active?"
      Height          =   255
      Left            =   195
      TabIndex        =   56
      Top             =   2640
      Visible         =   0   'False
      Width           =   1485
   End
   Begin VB.Label Label9 
      Alignment       =   1  'Right Justify
      Caption         =   " Tour Min days "
      Height          =   255
      Left            =   195
      TabIndex        =   20
      Top             =   2160
      Width           =   1485
   End
   Begin VB.Label Label4 
      Alignment       =   1  'Right Justify
      Caption         =   "Bonus Points"
      Height          =   255
      Left            =   195
      TabIndex        =   15
      Top             =   1680
      Width           =   1485
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      Caption         =   "Calculation Points"
      Height          =   255
      Left            =   195
      TabIndex        =   14
      Top             =   1200
      Width           =   1485
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      Caption         =   "Calculation Method"
      Height          =   375
      Left            =   195
      TabIndex        =   13
      Top             =   720
      Width           =   1485
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Description"
      Height          =   255
      Left            =   195
      TabIndex        =   0
      Top             =   240
      Width           =   1485
   End
End
Attribute VB_Name = "frmQantasLoyaltyModify"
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
Dim gPreviousIndex      As Integer

Public SelectedID       As String
Public lFormHeight      As Long
Public lFormWidth       As Long

Private Type InitialData
    Currency As String
    Office As String
    Department As String
    Customer As String
    CustomerType As String
    CustomerMarket As String
    AgencyChain As String
    AgentType As String
    AgentSubType As String
    Package As String
    brand As String
    TourMarket As String
    PackageType As String
    TourClass As String
    CruiseType As String
    Promotion As String
    PromotionCategory As String
    PromotionCatType As String
End Type
Dim OriginalData As InitialData

Private Sub cmdCancel_Click()

    Unload Me
    
End Sub

Private Sub cmbCustomer_KeyPress(KeyAscii As Integer)
Dim txtSQL$

    If KeyAscii = 13 Then
        If cmbCustomer.ListIndex >= 0 Then Exit Sub
        If Len(Trim$(cmbCustomer.Text)) <= 0 Then Exit Sub
        txtSQL$ = "SELECT customer_id, '(' + convert(varchar(6), Customer_id) + ') ' + name FROM dbo.customer (nolock) WHERE name LIKE '" & Trim$(FixQuote(cmbCustomer.Text)) & "%' ORDER BY name"
        Call LoadBox_wText(cmbCustomer, txtSQL$, 1, vALL)
        cmdCustomer(0).enabled = True
    End If

End Sub

Private Sub cmbCustomer_LostFocus()
Dim txtSQL$

    If cmbCustomer.ListIndex >= 0 Then Exit Sub
    If Len(Trim$(cmbCustomer.Text)) <= 0 Then Exit Sub
    txtSQL$ = "SELECT customer_id, '(' + convert(varchar(6), Customer_id) + ') ' + name FROM dbo.customer (nolock) WHERE name LIKE '" & Trim$(FixQuote(cmbCustomer.Text)) & "%' ORDER BY name"
    Call LoadBox_wText(cmbCustomer, txtSQL$, 1, vALL)
    cmdCustomer(0).enabled = True
    
End Sub

Private Sub cmdCustomer_Click(Index As Integer)
Dim i As Integer

    Select Case Index
    Case 0:     'Add
        If cmbCustomer.ItemData(cmbCustomer.ListIndex) > 0 Then
            For i = 2 To grdCustomer.Rows - 1
                If grdCustomer.TextMatrix(i, 1) = cmbCustomer.ItemData(cmbCustomer.ListIndex) Then
                    Call MsgBox("Customer is already selected in the list.", vbInformation, GetAppTitle)
                    Exit Sub
                End If
            Next i
            grdCustomer.AddItem ("" & vbTab & cmbCustomer.ItemData(cmbCustomer.ListIndex) & vbTab & Trim(Right(cmbCustomer.List(cmbCustomer.ListIndex), Len(cmbCustomer.List(cmbCustomer.ListIndex)) - InStr(cmbCustomer.List(cmbCustomer.ListIndex), ")"))) & vbTab & "")
        End If
    Case 1:     'Remove
        For i = Max(grdCustomer.row, grdCustomer.rowsel) To Min(grdCustomer.row, grdCustomer.rowsel) Step -1
            grdCustomer.row = i
            If grdCustomer.row > grdCustomer.FixedRows Then
                grdCustomer.RemoveItem (grdCustomer.row)
            End If
        Next i
    End Select
    
End Sub

Private Sub cmbPackage_KeyPress(KeyAscii As Integer)
Dim txtSQL$

    If KeyAscii = 13 Then
        If cmbPackage.ListIndex >= 0 Then Exit Sub
        If Len(Trim$(cmbPackage.Text)) <= 0 Then Exit Sub
        txtSQL$ = "SELECT package_id, '(' + convert(varchar(6), package_id) + ') ' + pckg_description FROM dbo.package_header (nolock) WHERE pckg_description LIKE '" & Trim$(FixQuote(cmbPackage.Text)) & "%' AND status1 <> 'C' AND pckg_type <> 1 ORDER BY pckg_description"
        Call LoadBox_wText(cmbPackage, txtSQL$, 1, vALL)
        cmdPackage(0).enabled = True
    End If

End Sub

Private Sub cmbPackage_LostFocus()
Dim txtSQL$

    If cmbPackage.ListIndex >= 0 Then Exit Sub
    If Len(Trim$(cmbPackage.Text)) <= 0 Then Exit Sub
    txtSQL$ = "SELECT package_id, '(' + convert(varchar(6), package_id) + ') ' + pckg_description FROM dbo.package_header (nolock) WHERE pckg_description LIKE '" & Trim$(FixQuote(cmbPackage.Text)) & "%' AND status1 <> 'C' AND pckg_type <> 1 ORDER BY pckg_description"
    Call LoadBox_wText(cmbPackage, txtSQL$, 1, vALL)
    cmdPackage(0).enabled = True
    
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
        For i = Max(grdPackage.row, grdPackage.rowsel) To Min(grdPackage.row, grdPackage.rowsel) Step -1
            grdPackage.row = i
            If grdPackage.row > grdPackage.FixedRows Then
                grdPackage.RemoveItem (grdPackage.row)
            End If
        Next i
    End Select
    
End Sub

Private Sub cmbPromotion_KeyPress(KeyAscii As Integer)
Dim txtSQL$

    If KeyAscii = 13 Then
        If cmbPromotion.ListIndex >= 0 Then Exit Sub
        If Len(Trim$(cmbPromotion.Text)) <= 0 Then Exit Sub
        txtSQL$ = "SELECT promotion_number, '(' + convert(varchar(6), promotion_number) + ') ' + description FROM dbo.promotion (nolock) WHERE description LIKE '" & Trim$(FixQuote(cmbPromotion.Text)) & "%' ORDER BY description"
        Call LoadBox_wText(cmbPromotion, txtSQL$, 1, vALL)
        cmdPromotion(0).enabled = True
    End If

End Sub

Private Sub cmbPromotion_LostFocus()
Dim txtSQL$

    If cmbPromotion.ListIndex >= 0 Then Exit Sub
    If Len(Trim$(cmbPromotion.Text)) <= 0 Then Exit Sub
    txtSQL$ = "SELECT promotion_number, '(' + convert(varchar(6), promotion_number) + ') ' + description FROM dbo.promotion (nolock) WHERE description LIKE '" & Trim$(FixQuote(cmbPromotion.Text)) & "%' ORDER BY description"
    Call LoadBox_wText(cmbPromotion, txtSQL$, 1, vALL)
    cmdPromotion(0).enabled = True
    
End Sub

Private Sub cmdPromotion_Click(Index As Integer)
Dim i As Integer

    Select Case Index
    Case 0:     'Add
        If cmbPromotion.ItemData(cmbPromotion.ListIndex) > 0 Then
            For i = 2 To grdPromotion.Rows - 1
                If grdPromotion.TextMatrix(i, 1) = cmbPromotion.ItemData(cmbPromotion.ListIndex) Then
                    Call MsgBox("Promotion is already selected in the list.", vbInformation, GetAppTitle)
                    Exit Sub
                End If
            Next i
            grdPromotion.AddItem ("" & vbTab & cmbPromotion.ItemData(cmbPromotion.ListIndex) & vbTab & Trim(Right(cmbPromotion.List(cmbPromotion.ListIndex), Len(cmbPromotion.List(cmbPromotion.ListIndex)) - InStr(cmbPromotion.List(cmbPromotion.ListIndex), ")"))) & vbTab & "")
        End If
    Case 1:     'Remove
        For i = Max(grdPromotion.row, grdPromotion.rowsel) To Min(grdPromotion.row, grdPromotion.rowsel) Step -1
            grdPromotion.row = i
            If grdPromotion.row > grdPromotion.FixedRows Then
                grdPromotion.RemoveItem (grdPromotion.row)
            End If
        Next i
    End Select
    
End Sub

Private Sub cmdSave_Click()
Dim txtSQL$
Dim x
Dim iB          As Integer
Dim errMsg      As String
Dim errIdx      As Integer
    
    ' Validate user has valid selections
    errMsg = ""
    errIdx = 1
    If Len(Trim(txtDescription)) <= 0 Then
        'iB = MsgBox("'Description' cannot be blank", vbCritical, GetAppTitle)
        'txtDescription.SetFocus
        'Exit Sub
        errMsg = errMsg & "'Description' cannot be blank" & vbNewLine
    End If
    If cmbCalcMethod.ListIndex = -1 Then
        iB = MsgBox("You must select a 'Calculation Method'", vbCritical, GetAppTitle)
        cmbCalcMethod.SetFocus
        Exit Sub
    End If
    If CDate(DTPickerBookingDateTo) < CDate(DTPickerBookingDateFrom) Then
        iB = MsgBox("Booking 'Date To' is less than 'Date From'", vbCritical, GetAppTitle)
        Exit Sub
    End If
    If CDate(DTPickerBookingDateTo) > CDate(DTPickerDepartDateTo) Then
        iB = MsgBox("Booking 'Date To' is greater than Departure 'Date To'", vbCritical, GetAppTitle)
        Exit Sub
    End If
    If CDate(DTPickerDepartDateTo) < CDate(DTPickerDepartDateFrom) Then
        iB = MsgBox("Departure 'Date To' is less than 'Date From'", vbCritical, GetAppTitle)
        Exit Sub
    End If
    GetCommaCodes_wDash lstCurrency, OriginalData.Currency
    If Trim(OriginalData.Currency) = "" Then
        iB = MsgBox("No 'Currency' selected", vbCritical, GetAppTitle)
        Exit Sub
    End If
    GetCommaCodes lstOffice, OriginalData.Office
    If Trim(OriginalData.Office) = "" Then
        iB = MsgBox("No 'Office' selected", vbCritical, GetAppTitle)
        Exit Sub
    End If
    GetCommaCodes lstDepartment, OriginalData.Department
    If Trim(OriginalData.Department) = "" Then
        iB = MsgBox("No 'Departments' selected", vbCritical, GetAppTitle)
        Exit Sub
    End If
    GetCommaCodes lstCustomerType, OriginalData.CustomerType
    If Trim(OriginalData.CustomerType) = "" Then
        iB = MsgBox("No 'Customer Types' selected", vbCritical, GetAppTitle)
        Exit Sub
    End If
    GetCommaCodes lstCustomerMarket, OriginalData.CustomerMarket
    If Trim(OriginalData.CustomerMarket) = "" Then
        iB = MsgBox("No 'Customer Markets' selected", vbCritical, GetAppTitle)
        Exit Sub
    End If
    GetCommaCodes lstAgencyChain, OriginalData.AgencyChain
    If Trim(OriginalData.AgencyChain) = "" Then
        iB = MsgBox("No 'Agency Chains' selected", vbCritical, GetAppTitle)
        Exit Sub
    End If
    GetCommaCodes lstAgencyType, OriginalData.AgentType
    If Trim(OriginalData.AgentType) = "" Then
        iB = MsgBox("No 'Agency Types' selected", vbCritical, GetAppTitle)
        Exit Sub
    End If
    GetCommaCodes lstAgencySubType, OriginalData.AgentSubType
    If Trim(OriginalData.AgentSubType) = "" Then
        iB = MsgBox("No 'Agency Sub Types' selected", vbCritical, GetAppTitle)
        Exit Sub
    End If
    GetCommaCodes lstBrand, OriginalData.brand
    If Trim(OriginalData.brand) = "" Then
        iB = MsgBox("No 'Brands' selected", vbCritical, GetAppTitle)
        Exit Sub
    End If
    GetCommaCodes lstTourMarket, OriginalData.TourMarket
    If Trim(OriginalData.TourMarket) = "" Then
        iB = MsgBox("No 'Tour Markets' selected", vbCritical, GetAppTitle)
        Exit Sub
    End If
    GetCommaCodes lstPackageType, OriginalData.PackageType
    If Trim(OriginalData.PackageType) = "" Then
        iB = MsgBox("No 'Packages Types' selected", vbCritical, GetAppTitle)
        Exit Sub
    End If
    GetCommaCodes lstTourClass, OriginalData.TourClass
    If Trim(OriginalData.TourClass) = "" Then
        iB = MsgBox("No 'Tour Classifications' selected", vbCritical, GetAppTitle)
        Exit Sub
    End If
    GetCommaCodes_wBlank lstCruiseType, OriginalData.CruiseType
    If Trim(OriginalData.CruiseType) = "" Then
        'iB = MsgBox("No 'Cruise Types' selected", vbCritical, GetAppTitle)
        'tabInvoice.tabs.item(15).Selected = True
        'Exit Sub
        errMsg = errMsg & "No 'Cruise Types' selected" & vbNewLine
        errIdx = 15
    End If
    GetCommaCodes lstPromoCategoryExcl, OriginalData.PromotionCategory
    'If Trim(OriginalData.PromotionCategory) = "" Then
        'iB = MsgBox("No 'Promotion Categories' selected", vbCritical, GetAppTitle)
        'tabInvoice.tabs.item(17).Selected = True
        'Exit Sub
        'errMsg = errMsg & "No 'Promotion Categories' selected" & vbNewLine
        'errIdx = 17
    'End If
    GetCommaCodes lstPromoCatTypeExcl, OriginalData.PromotionCatType
    'If Trim(OriginalData.PromotionCatType) = "" Then
        'iB = MsgBox("No 'Promotion Category Types' selected", vbCritical, GetAppTitle)
        'tabInvoice.tabs.item(18).Selected = True
        'Exit Sub
        'errMsg = errMsg & "No 'Promotion Category Types' selected" & vbNewLine
        'errIdx = 18
    'End If
    
    If errMsg <> "" Then
        iB = MsgBox(errMsg, vbCritical, GetAppTitle)
        tabInvoice.tabs.item(errIdx).Selected = True
        Exit Sub
    End If
    
    If grdCustomer.Rows > grdCustomer.FixedRows + 1 Then
        lstCustomerType.Selected(0) = True
        lstCustomerMarket.Selected(0) = True
        lstAgencyChain.Selected(0) = True
        lstAgencyType.Selected(0) = True
        lstAgencySubType.Selected(0) = True
    End If
       
    If grdPackage.Rows > grdPackage.FixedRows + 1 Then
        lstBrand.Selected(0) = True
        lstPackageType.Selected(0) = True
        lstTourMarket.Selected(0) = True
        lstTourClass.Selected(0) = True
    End If
    
    If grdPromotion.Rows > grdPromotion.FixedRows + 1 Then
        lstPromoCategoryExcl.Selected(0) = True
        lstPromoCatTypeExcl.Selected(0) = True
    End If
    
    If Trim(frmQantasLoyaltyModify.SelectedID) = "" Or Trim(frmQantasLoyaltyModify.SelectedID) = "0" Then
        ' New
        txtSQL$ = "Insert Into dbo.QFF_PointsCalculationMatrix (Description, MatrixAction, MatrixRate, MatrixBonus, BookStartDate, BookEndDate, DepartureStartDate, DepartureEndDate, "
        txtSQL$ = txtSQL$ & "TourMinDays, Currency, OfficeID, DepartmentID, CustomerID, CustomerType, CustomerMarketId, AgencyChainCode, AgencyCode, AgencySubCode, PackageID,  "
        txtSQL$ = txtSQL$ & "BrandId, TourMarketId, PackageType, TourClassificationId, CruiseType, PromotionId, Excl_PromotionCategory, Excl_PromotionCategoryType, IsActive) values ("
        txtSQL$ = txtSQL$ & "'" & FixQuote(Trim(txtDescription.Text)) & "', "
        txtSQL$ = txtSQL$ & cmbCalcMethod.ListIndex & ", "
        txtSQL$ = txtSQL$ & Val(txtCalcPoints.Text) & ", "
        txtSQL$ = txtSQL$ & Val(txtBonusPoints.Text) & ", "
        txtSQL$ = txtSQL$ & "'" & Format(DTPickerBookingDateFrom.Value, "DD MMM YYYY") & "', "
        txtSQL$ = txtSQL$ & "'" & Format(DTPickerBookingDateTo.Value, "DD MMM YYYY") & "', "
        txtSQL$ = txtSQL$ & "'" & Format(DTPickerDepartDateFrom.Value, "DD MMM YYYY") & "', "
        txtSQL$ = txtSQL$ & "'" & Format(DTPickerDepartDateTo.Value, "DD MMM YYYY") & "', "
        txtSQL$ = txtSQL$ & Val(txtMinDays.Text) & ", "
        
         ' Currency
        txtSQL$ = txtSQL$ & "'" & Trim(OriginalData.Currency) & "', "
         ' Office
        txtSQL$ = txtSQL$ & "'" & Trim(OriginalData.Office) & "', "
         ' Department
        txtSQL$ = txtSQL$ & "'" & Trim(OriginalData.Department) & "', "
        ' Customer ID
        GetCommaCodesFromGrid grdCustomer, OriginalData.Customer
        txtSQL$ = txtSQL$ & "'" & Trim(OriginalData.Customer) & "', "
        ' Customer Type
        txtSQL$ = txtSQL$ & "'" & Trim(OriginalData.CustomerType) & "', "
        ' Customer Market
        txtSQL$ = txtSQL$ & "'" & Trim(OriginalData.CustomerMarket) & "', "
        ' Agency Chain
        txtSQL$ = txtSQL$ & "'" & Trim(OriginalData.AgencyChain) & "', "
        ' Agency Type Code
        txtSQL$ = txtSQL$ & "'" & Trim(OriginalData.AgentType) & "', "
        ' Agency Sub Type
        txtSQL$ = txtSQL$ & "'" & Trim(OriginalData.AgentSubType) & "', "
         ' Package ID
        GetCommaCodesFromGrid grdPackage, OriginalData.Package
        txtSQL$ = txtSQL$ & "'" & Trim(OriginalData.Package) & "', "
        ' Brand ID
        txtSQL$ = txtSQL$ & "'" & Trim(OriginalData.brand) & "', "
        ' Tour Market
        txtSQL$ = txtSQL$ & "'" & Trim(OriginalData.TourMarket) & "', "
        ' Package Type
        txtSQL$ = txtSQL$ & "'" & Trim(OriginalData.PackageType) & "', "
        ' Tour Class
        txtSQL$ = txtSQL$ & "'" & Trim(OriginalData.TourClass) & "', "
        ' Cruise Type
        txtSQL$ = txtSQL$ & "'" & Trim(OriginalData.CruiseType) & "', "
        ' Promotion ID
        GetCommaCodesFromGrid grdPromotion, OriginalData.Promotion
        txtSQL$ = txtSQL$ & "'" & Trim(OriginalData.Promotion) & "', "
        ' Promotion Category
        txtSQL$ = txtSQL$ & "'" & Trim(OriginalData.PromotionCategory) & "', "
        ' Promotion Category Type
        txtSQL$ = txtSQL$ & "'" & Trim(OriginalData.PromotionCatType) & "', "
        ' Is Active
        txtSQL$ = txtSQL$ & chkIsActive.Value & ")"
         
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            iB = MsgBox(" Unable to Save record - " & Err.Description, vbCritical, GetAppTitle)
        Else
            iB = MsgBox(" Your data has been successfully saved", vbInformation, GetAppTitle)
        End If
    Else
        ' Modify
        txtSQL$ = "Update dbo.QFF_PointsCalculationMatrix Set "
        txtSQL$ = txtSQL$ & "Description = '" & FixQuote(Trim(txtDescription.Text)) & "', "
        txtSQL$ = txtSQL$ & "MatrixAction = " & cmbCalcMethod.ListIndex & ", "
        txtSQL$ = txtSQL$ & "MatrixRate = " & Val(txtCalcPoints.Text) & ", "
        txtSQL$ = txtSQL$ & "MatrixBonus = " & Val(txtBonusPoints.Text) & ", "
        txtSQL$ = txtSQL$ & "BookStartDate = '" & Format(DTPickerBookingDateFrom.Value, "DD MMM YYYY") & "', "
        txtSQL$ = txtSQL$ & "BookEndDate = '" & Format(DTPickerBookingDateTo.Value, "DD MMM YYYY") & "', "
        txtSQL$ = txtSQL$ & "DepartureStartDate = '" & Format(DTPickerDepartDateFrom.Value, "DD MMM YYYY") & "', "
        txtSQL$ = txtSQL$ & "DepartureEndDate = '" & Format(DTPickerDepartDateTo.Value, "DD MMM YYYY") & "', "
        txtSQL$ = txtSQL$ & "TourMinDays = " & Val(txtMinDays.Text) & ", "
        
        txtSQL$ = txtSQL$ & "Currency = '" & Trim(OriginalData.Currency) & "', "
        txtSQL$ = txtSQL$ & "OfficeID = '" & Trim(OriginalData.Office) & "', "
        txtSQL$ = txtSQL$ & "DepartmentID = '" & Trim(OriginalData.Department) & "', "
        GetCommaCodesFromGrid grdCustomer, OriginalData.Customer
        txtSQL$ = txtSQL$ & "CustomerId = '" & Trim(OriginalData.Customer) & "', "
        txtSQL$ = txtSQL$ & "CustomerType = '" & Trim(OriginalData.CustomerType) & "', "
        txtSQL$ = txtSQL$ & "CustomerMarketId = '" & Trim(OriginalData.CustomerMarket) & "', "
        txtSQL$ = txtSQL$ & "AgencyChainCode = '" & Trim(OriginalData.AgencyChain) & "', "
        txtSQL$ = txtSQL$ & "AgencyCode = '" & Trim(OriginalData.AgentType) & "', "
        txtSQL$ = txtSQL$ & "AgencySubCode = '" & Trim(OriginalData.AgentSubType) & "', "
        GetCommaCodesFromGrid grdPackage, OriginalData.Package
        txtSQL$ = txtSQL$ & "PackageId = '" & Trim(OriginalData.Package) & "', "
        txtSQL$ = txtSQL$ & "BrandId = '" & Trim(OriginalData.brand) & "', "
        txtSQL$ = txtSQL$ & "TourMarketId = '" & Trim(OriginalData.TourMarket) & "', "
        txtSQL$ = txtSQL$ & "PackageType = '" & Trim(OriginalData.PackageType) & "', "
        txtSQL$ = txtSQL$ & "TourClassificationId = '" & Trim(OriginalData.TourClass) & "', "
        txtSQL$ = txtSQL$ & "CruiseType = '" & Trim(OriginalData.CruiseType) & "', "
        GetCommaCodesFromGrid grdPromotion, OriginalData.Promotion
        txtSQL$ = txtSQL$ & "PromotionId = '" & Trim(OriginalData.Promotion) & "', "
        txtSQL$ = txtSQL$ & "Excl_PromotionCategory = '" & Trim(OriginalData.PromotionCategory) & "', "
        txtSQL$ = txtSQL$ & "Excl_PromotionCategoryType = '" & Trim(OriginalData.PromotionCatType) & "', "
        txtSQL$ = txtSQL$ & "IsActive = " & chkIsActive.Value
        txtSQL$ = txtSQL$ & " where id = " & Trim(frmQantasLoyaltyModify.SelectedID)
        
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            iB = MsgBox(" Unable to Modify record - " & Err.Description, vbCritical, GetAppTitle)
        Else
            iB = MsgBox(" Your data has been successfully updated", vbInformation, GetAppTitle)
        End If
    End If
    
    gCHANGE = True
    Unload Me
    
End Sub

'Private Sub DTPickerBookingDateFrom_Change()
'    DTPickerBookingDateTo.Value = DTPickerBookingDateFrom.Value
'End Sub

'Private Sub DTPickerDepartDateFrom_Change()
'    DTPickerDepartDateTo.Value = DTPickerDepartDateFrom.Value
'End Sub

Private Sub Form_Activate()
On Error Resume Next

    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If
    
    PopulateForm
    
End Sub

Private Sub Form_Load()

    LoadForm
        
    Call InitForm(Me)
    
    Loading = True
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)

End Sub

Private Sub lstCurrency_Click()
    
    Call ToggleSelectAll(lstCurrency)
    
End Sub

Private Sub lstCurrency_LostFocus()
Dim i As Integer

    OriginalData.Currency = ""
    For i = 0 To lstCurrency.ListCount - 1
        If lstCurrency.Selected(i) = True Then OriginalData.Currency = OriginalData.Currency & lstCurrency.ItemData(i) & ","
    Next i
    
End Sub

Private Sub lstOffice_Click()
    
    Call ToggleSelectAll(lstOffice)
    
End Sub

Private Sub lstOffice_LostFocus()
Dim i As Integer

    OriginalData.Office = ""
    For i = 0 To lstOffice.ListCount - 1
        If lstOffice.Selected(i) = True Then OriginalData.Office = OriginalData.Office & lstOffice.ItemData(i) & ","
    Next i
    
End Sub

Private Sub lstDepartment_Click()

    Call ToggleSelectAll(lstDepartment)
    
End Sub

Private Sub lstDepartment_LostFocus()
Dim i As Integer

    OriginalData.Department = ""
    For i = 0 To lstDepartment.ListCount - 1
        If lstDepartment.Selected(i) = True Then OriginalData.Department = OriginalData.Department & lstDepartment.ItemData(i) & ","
    Next i

End Sub

Private Sub lstCustomerType_Click()
    
    Call ToggleSelectAll(lstCustomerType)
    
End Sub

Private Sub lstCustomerType_LostFocus()
Dim i As Integer

    OriginalData.CustomerType = ""
    For i = 0 To lstCustomerType.ListCount - 1
        If lstCustomerType.Selected(i) = True Then OriginalData.CustomerType = OriginalData.CustomerType & lstCustomerType.ItemData(i) & ","
    Next i
    
End Sub

Private Sub lstCustomerMarket_Click()
    
    Call ToggleSelectAll(lstCustomerMarket)
    
End Sub

Private Sub lstCustomerMarket_LostFocus()
Dim i As Integer

    OriginalData.CustomerMarket = ""
    For i = 0 To lstCustomerMarket.ListCount - 1
        If lstCustomerMarket.Selected(i) = True Then OriginalData.CustomerMarket = OriginalData.CustomerMarket & lstCustomerMarket.ItemData(i) & ","
    Next i
  
End Sub

Private Sub lstAgencyChain_Click()
    
    Call ToggleSelectAll(lstAgencyChain)
    
End Sub

Private Sub lstAgencyChain_LostFocus()
Dim i As Integer

    OriginalData.AgencyChain = ""
    For i = 0 To lstAgencyChain.ListCount - 1
        If lstAgencyChain.Selected(i) = True Then OriginalData.AgencyChain = OriginalData.AgencyChain & lstAgencyChain.ItemData(i) & ","
    Next i
    
End Sub

Private Sub lstAgencyType_Click()
    
    Call ToggleSelectAll(lstAgencyType)
    
End Sub

Private Sub lstAgencyType_LostFocus()
Dim i As Integer

    OriginalData.AgentType = ""
    For i = 0 To lstAgencyType.ListCount - 1
        If lstAgencyType.Selected(i) = True Then OriginalData.AgentType = OriginalData.AgentType & lstAgencyType.ItemData(i) & ","
    Next i
    
End Sub

Private Sub lstAgencySubType_Click()
    
    Call ToggleSelectAll(lstAgencySubType)
    
End Sub

Private Sub lstAgencySubType_LostFocus()
Dim i As Integer

    OriginalData.AgentSubType = ""
    For i = 0 To lstAgencySubType.ListCount - 1
        If lstAgencySubType.Selected(i) = True Then OriginalData.AgentSubType = OriginalData.AgentSubType & lstAgencySubType.ItemData(i) & ","
    Next i
    
End Sub

Private Sub lstBrand_Click()
    
    Call ToggleSelectAll(lstBrand)
    
End Sub

Private Sub lstBrand_LostFocus()
Dim i As Integer

    OriginalData.brand = ""
    For i = 0 To lstBrand.ListCount - 1
        If lstBrand.Selected(i) = True Then OriginalData.brand = OriginalData.brand & lstBrand.ItemData(i) & ","
    Next i
    
End Sub

Private Sub lstTourMarket_Click()
    
    Call ToggleSelectAll(lstTourMarket)
    
End Sub

Private Sub lstTourMarket_LostFocus()
Dim i As Integer

    OriginalData.TourMarket = ""
    For i = 0 To lstTourMarket.ListCount - 1
        If lstTourMarket.Selected(i) = True Then OriginalData.TourMarket = OriginalData.TourMarket & lstTourMarket.ItemData(i) & ","
    Next i
    
End Sub

Private Sub lstTourClass_Click()
    
    Call ToggleSelectAll(lstTourClass)
    
End Sub

Private Sub lstTourClass_LostFocus()
Dim i As Integer

    OriginalData.TourClass = ""
    For i = 0 To lstTourClass.ListCount - 1
        If lstTourClass.Selected(i) = True Then OriginalData.TourClass = OriginalData.TourClass & lstTourClass.ItemData(i) & ","
    Next i
    
End Sub

Private Sub lstPackageType_Click()

    Call ToggleSelectAll(lstPackageType)
    
End Sub

Private Sub lstPackageType_LostFocus()
Dim i As Integer

    OriginalData.PackageType = ""
    For i = 0 To lstPackageType.ListCount - 1
        If lstPackageType.Selected(i) = True Then OriginalData.PackageType = OriginalData.PackageType & lstPackageType.ItemData(i) & ","
    Next i
    
End Sub

Private Sub lstCruiseType_Click()

    'Call ToggleSelectAll(lstCruiseType)
    
End Sub

Private Sub lstCruiseType_LostFocus()
Dim i As Integer

    OriginalData.CruiseType = ""
    For i = 0 To lstCruiseType.ListCount - 1
        If lstCruiseType.Selected(i) = True Then OriginalData.CruiseType = OriginalData.CruiseType & lstCruiseType.ItemData(i) & ","
    Next i
    
End Sub

Private Sub lstPromoCategoryExcl_Click()

    Call ToggleSelectAll(lstPromoCategoryExcl)
    
End Sub

Private Sub lstPromoCategoryExcl_LostFocus()
Dim i As Integer

    OriginalData.PromotionCategory = ""
    For i = 0 To lstPromoCategoryExcl.ListCount - 1
        If lstPromoCategoryExcl.Selected(i) = True Then OriginalData.PromotionCategory = OriginalData.PromotionCategory & lstPromoCategoryExcl.ItemData(i) & ","
    Next i

End Sub

Private Sub lstPromoCatTypeExcl_Click()

    Call ToggleSelectAll(lstPromoCatTypeExcl)
    
End Sub

Private Sub lstPromoCatTypeExcl_LostFocus()
Dim i As Integer

    OriginalData.PromotionCatType = ""
    For i = 0 To lstPromoCatTypeExcl.ListCount - 1
        If lstPromoCatTypeExcl.Selected(i) = True Then OriginalData.PromotionCatType = OriginalData.PromotionCatType & lstPromoCatTypeExcl.ItemData(i) & ","
    Next i

End Sub

Private Sub tabInvoice_BeforeClick(Cancel As Integer)

    gPreviousIndex = tabInvoice.SelectedItem.Index
    
End Sub

Private Sub tabInvoice_Click()

    If (tabInvoice.SelectedItem.Index > 1 And tabInvoice.SelectedItem.Index < 7) And (grdCustomer.Rows > (grdCustomer.FixedRows + 1)) Then
        Call MsgBox("Customer filtering is not applicable when a specific Customer has been selected.", vbOKOnly, GetAppTitle)
        tabInvoice.SelectedItem = tabInvoice.tabs(gPreviousIndex)
        Exit Sub
    End If

    If (tabInvoice.SelectedItem.Index > 7 And tabInvoice.SelectedItem.Index < 12) And (grdPackage.Rows > (grdPackage.FixedRows + 1)) Then
        Call MsgBox("Package filtering is not applicable when a specific Package has been selected.", vbOKOnly, GetAppTitle)
        tabInvoice.SelectedItem = tabInvoice.tabs(gPreviousIndex)
        Exit Sub
    End If
    
    If (tabInvoice.SelectedItem.Index > 16 And tabInvoice.SelectedItem.Index < 19) And (grdPromotion.Rows > (grdPromotion.FixedRows + 1)) Then
        Call MsgBox("Promotion filtering is not applicable when a specific Promotion has been selected.", vbOKOnly, GetAppTitle)
        tabInvoice.SelectedItem = tabInvoice.tabs(gPreviousIndex)
        Exit Sub
    End If
    
    Select Case tabInvoice.SelectedItem.Index
        Case 1:
            fraCustomer.ZOrder 0
        Case 2:
            fraCustomerTypes.ZOrder 0
        Case 3:
            fraCustomerMarkets.ZOrder 0
        Case 4:
            fraAgencyChain.ZOrder 0
        Case 5:
            fraAgencyType.ZOrder 0
        Case 6:
            fraAgencySubType.ZOrder 0
        Case 7:
            fraPackage.ZOrder 0
        Case 8:
            fraBrand.ZOrder 0
        Case 9:
            fraTourMarket.ZOrder 0
        Case 10:
            fraPackageType.ZOrder 0
        Case 11:
            fraTourClass.ZOrder 0
        Case 12:
            fraCurrency.ZOrder 0
        Case 13:
            fraOffice.ZOrder 0
        Case 14:
            fraDepartment.ZOrder 0
        Case 15:
            fraCruiseType.ZOrder 0
        Case 16:
            fraPromotion.ZOrder 0
        Case 17:
            fraPromoCategoryExcl.ZOrder 0
        Case 18:
            fraPromoCatTypeExcl.ZOrder 0
    End Select

End Sub

Private Sub txtBonusPoints_KeyPress(KeyAscii As Integer)

    'Allow Backspace & delete keys
    If KeyAscii = 8 Or KeyAscii = 127 Then
        Exit Sub
    End If
    'Only allow characters 0 thru 9 and .
    If (KeyAscii > 47 And KeyAscii < 58) Or KeyAscii = 46 Then
    Else
        KeyAscii = 0
        Exit Sub
    End If

End Sub


Private Sub txtBonusPoints_KeyUp(KeyCode As Integer, Shift As Integer)

    If Trim(txtBonusPoints) = "" Or Val(txtBonusPoints.Text) < 0 Then
        txtBonusPoints = 0
    End If

End Sub

Private Sub txtCalcPoints_KeyPress(KeyAscii As Integer)

    'Allow Backspace & delete keys
    If KeyAscii = 8 Or KeyAscii = 127 Then
        Exit Sub
    End If
    'Only allow characters 0 thru 9 and .
    If (KeyAscii > 47 And KeyAscii < 58) Or KeyAscii = 46 Then
    Else
        KeyAscii = 0
        Exit Sub
    End If

End Sub

Private Sub txtCalcPoints_KeyUp(KeyCode As Integer, Shift As Integer)

    If Trim(txtCalcPoints) = "" Or Val(txtCalcPoints.Text) < 0 Then
        txtCalcPoints = 0
    End If

End Sub

Private Sub txtMinDays_KeyPress(KeyAscii As Integer)

    'Allow Backspace & delete keys
    If KeyAscii = 8 Or KeyAscii = 127 Then
        Exit Sub
    End If
    'Only allow characters 0 thru 9 and .
    If (KeyAscii > 47 And KeyAscii < 58) Or KeyAscii = 46 Then
    Else
        KeyAscii = 0
        Exit Sub
    End If
    
End Sub

Private Sub txtMinDays_KeyUp(KeyCode As Integer, Shift As Integer)

    If Trim(txtMinDays) = "" Or Val(txtMinDays.Text) < 1 Then
        txtMinDays = 1
    End If
    
End Sub

' ##################################################################################################################

Private Function BuildDependencyQuery(lstParent As ListBox, strFieldName As String) As String
Dim strValues As String

    BuildDependencyQuery = ""
    GetCommaCodes lstParent, strValues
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
        
        Case "lstOffice":
            Set lstDependant = lstDepartment
            txtSQL$ = BuildDependencyQuery(lstOffice, "department.office_id")
            If Len(txtSQL$) > 0 Then
                txtSQL$ = " WHERE" & mId(txtSQL$, 5)
            End If
            txtSQL$ = "SELECT department_id, office_name + ' - ' + department FROM dbo.department LEFT JOIN dbo.office ON department.office_id = office.office_id" & _
                txtSQL$ & " ORDER BY office_name, department"
        Case "lstCustomerType":
            Set lstDependant = lstCustomerMarket
            txtSQL$ = "SELECT DISTINCT market_code, CustomerMarket FROM dbo.vw_CustomerGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND market_code <> 0" & _
                BuildDependencyQuery(lstCustomerType, "customer_code") & _
                " ORDER BY CustomerMarket"
        Case "lstCustomerMarket":
            Set lstDependant = lstAgencyChain
            txtSQL$ = "SELECT DISTINCT agency_chain_code, RetailChain FROM dbo.vw_CustomerGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND agency_chain_code <> 0" & _
                BuildDependencyQuery(lstCustomerType, "customer_code") & _
                BuildDependencyQuery(lstCustomerMarket, "market_code") & _
                " ORDER BY RetailChain"
        Case "lstAgencyChain":
            Set lstDependant = lstAgencyType
            txtSQL$ = "SELECT DISTINCT agency_code, AgencyType FROM dbo.vw_CustomerGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND agency_code <> 0" & _
                BuildDependencyQuery(lstCustomerType, "customer_code") & _
                BuildDependencyQuery(lstCustomerMarket, "market_code") & _
                BuildDependencyQuery(lstAgencyChain, "agency_chain_code") & _
                " ORDER BY AgencyType"
        Case "lstAgencyType":
            Set lstDependant = lstAgencySubType
            txtSQL$ = "SELECT DISTINCT agency_subtype_code, AgencySubType FROM dbo.vw_CustomerGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND agency_subtype_code <> 0" & _
                BuildDependencyQuery(lstCustomerType, "customer_code") & _
                BuildDependencyQuery(lstCustomerMarket, "market_code") & _
                BuildDependencyQuery(lstAgencyChain, "agency_chain_code") & _
                BuildDependencyQuery(lstAgencyType, "agency_code") & _
                " ORDER BY AgencySubType"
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
        End Select
        
        If Not lstDependant Is Nothing Then
            Call LoadBox_wText(lstDependant, txtSQL$, 0, vALL)
            lstDependant.Selected(0) = True
            lstDependant.Refresh
            Call CheckDependencies(lstDependant)
        End If
    End If

End Sub

Private Sub GetCommaCodes(ByRef Control As Object, ByRef OutPutArray As String)
Dim x   As Integer

    ' Create a string containing the ID's (stored in the Lookup table) for items the user has selected from different list boxes eg 2,5,100,234
    OutPutArray = ""
    If Control.Selected(0) = True Then
        OutPutArray = "0,"
    Else
        For x = 1 To Control.ListCount - 1
            If Control.Selected(x) = True Then OutPutArray = OutPutArray & Control.ItemData(x) & ","
        Next x
    End If
    If Len(OutPutArray) > 0 Then OutPutArray = mId(OutPutArray, 1, Len(OutPutArray) - 1)
      
End Sub

Private Sub GetCommaCodes_wBlank(ByRef Control As Object, ByRef OutPutArray As String)
Dim x   As Integer

    ' Create a string containing the ID's (stored in the Lookup table) for items the user has selected from different list boxes eg 2,5,100,234
    OutPutArray = ""
    For x = 0 To Control.ListCount - 1
        If Control.Selected(x) = True Then OutPutArray = OutPutArray & Control.ItemData(x) & ","
    Next x
    If Len(OutPutArray) > 0 Then OutPutArray = mId(OutPutArray, 1, Len(OutPutArray) - 1)
      
End Sub

Private Sub GetCommaCodes_wDash(ByRef Control As Object, ByRef OutPutArray As String)
Dim x   As Integer

    ' Create a string containing the ID's (stored in the Lookup table) for items the user has selected from different list boxes eg 2,5,100,234
    OutPutArray = ""
    If Control.Selected(0) = True Then
        OutPutArray = "0,"
    Else
        For x = 1 To Control.ListCount - 1
            If Control.Selected(x) = True Then OutPutArray = OutPutArray & Trim$(Split(Control.List(x), "-")(0)) & ","
        Next x
    End If
    If Len(OutPutArray) > 0 Then OutPutArray = mId(OutPutArray, 1, Len(OutPutArray) - 1)
      
End Sub

Private Sub GetCommaCodesFromGrid(ByRef Control As Object, ByRef OutPutArray As String)
Dim x   As Integer

    ' Create a string containing the ID's (stored in the Lookup table) for items the user has selected from different list boxes eg 2,5,100,234
    OutPutArray = ""
    If Control.Rows < 3 Then
        OutPutArray = "0,"
    Else
        For x = 2 To Control.Rows - 1
            If Trim(Control.TextMatrix(x, 1)) <> "" Then OutPutArray = OutPutArray & Trim(Control.TextMatrix(x, 1)) & ","
        Next x
    End If
    If Len(OutPutArray) > 0 Then OutPutArray = mId(OutPutArray, 1, Len(OutPutArray) - 1)
      
End Sub

Private Sub SetCommaCodes(lstValues As ListBox, strItems As String)
Dim i As Integer, j As Integer
Dim aryItems() As String

    If Len(strItems) > 0 And lstValues.ListCount > 0 Then
        If strItems = "0" Then
            lstValues.Selected(0) = True
        Else
            'Loading = True
            lstValues.Selected(0) = False
            aryItems = Split(strItems, ",")
            For i = 1 To lstValues.ListCount - 1
                lstValues.Selected(i) = False
                For j = 0 To UBound(aryItems)
                    If lstValues.ItemData(i) = Val(aryItems(j)) Then
                        lstValues.Selected(i) = True
                        Exit For
                    End If
                Next j
            Next i
            'Loading = False
        End If
    End If
    Call CheckDependencies(lstValues)
    
End Sub

Private Sub SetCommaCodes_wBlank(lstValues As ListBox, strItems As String)
Dim i As Integer, j As Integer
Dim aryItems() As String

    If Len(strItems) > 0 And lstValues.ListCount > 0 Then
        'Loading = True
        aryItems = Split(strItems, ",")
        For i = 0 To lstValues.ListCount - 1
            lstValues.Selected(i) = False
            For j = 0 To UBound(aryItems)
                If lstValues.ItemData(i) = Val(aryItems(j)) Then
                    lstValues.Selected(i) = True
                    Exit For
                End If
            Next j
        Next i
        'Loading = False
    End If
    Call CheckDependencies(lstValues)
    
End Sub

Private Sub LoadForm()
Dim txtSQL$

    Loading = True
    
    ' Load Calculation Methods
    cmbCalcMethod.clear
    txtSQL$ = "Select Description From Lookup Where Type = 'QFF CALCULATION METHOD'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        Do Until RECSET(0).EOF
            cmbCalcMethod.AddItem RECSET(0)("Description")
            RECSET(0).MoveNext
        Loop
    End If
    
    DTPickerBookingDateFrom = Now
    DTPickerBookingDateTo = Now
    DTPickerDepartDateFrom = Now
    DTPickerDepartDateTo = Now
    
    'Load Currency
    txtSQL$ = "SELECT DISTINCT 0, currency_code + ' - ' + description, currency_code FROM dbo.curr (nolock) WHERE base_currency = '" & gCurr & "' AND currency_type = 2 ORDER BY currency_code"
    Call LoadBox_wText(lstCurrency, txtSQL, 0, vALL)

    'Load Booking Office
    txtSQL$ = "SELECT office_id, office_name FROM dbo.office (nolock) ORDER BY office_name"
    Call LoadBox_wText(lstOffice, txtSQL$, 0, vALL)

    'Load Booking Department
    txtSQL$ = "SELECT department_id, office_name + ' - ' + department FROM dbo.department LEFT JOIN dbo.office ON department.office_id = office.office_id" & _
        " ORDER BY office_name, department"
    Call LoadBox_wText(lstDepartment, txtSQL$, 0, vALL)
    
   'Load Customer Types
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'CUSTOMER' AND id > 0 ORDER BY description"
    Call LoadBox_wText(lstCustomerType, txtSQL$, 0, vALL)

    'Load Customer Markets
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'CUSTOMER MARKET' AND id > 0 ORDER BY description"
    Call LoadBox_wText(lstCustomerMarket, txtSQL$, 0, vALL)
    
    'Load Agency Chain
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'AGENCY CHAIN' AND id > 0 ORDER BY description"
    Call LoadBox_wText(lstAgencyChain, txtSQL$, 0, vALL)
    
     'Load Agency Type
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'AGENT TYPE' AND id > 0 ORDER BY description"
    Call LoadBox_wText(lstAgencyType, txtSQL$, 0, vALL)
    
    'Load Agency Sub Type
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'AGENT SUB TYPE' AND id > 0 ORDER BY description"
    Call LoadBox_wText(lstAgencySubType, txtSQL$, 0, vALL)
        
    'Load Brand
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'BRAND TYPE' AND id > 0 ORDER BY description"
    Call LoadBox_wText(lstBrand, txtSQL$, 0, vALL)

    'Load Tour Market
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'TOUR MARKET TYPE' AND id > 0  ORDER BY description"
    Call LoadBox_wText(lstTourMarket, txtSQL$, 0, vALL)
    
    'Load Package Type
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'PACKAGE TYPE' AND id > 0 ORDER BY description"
    Call LoadBox_wText(lstPackageType, txtSQL$, 0, vALL)

    'Load Tour Classification & Exclude
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'TOUR CLASSIFICATION TYPE' AND id > 0 ORDER BY description"
    Call LoadBox_wText(lstTourClass, txtSQL$, 0, vALL)
    
    'Load Cruise Type
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'CRUISE TYPE' AND id > 0 ORDER BY description"
    Call LoadBox_wText(lstCruiseType, txtSQL$, 0, "[Blank]")
    
    'Load Promotion Category
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'PROMOTION CATEGORY' AND id > 0 ORDER BY description"
    Call LoadBox_wText(lstPromoCategoryExcl, txtSQL$, 0, vALL)
    
    'Load Promotion Category Type
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'PROMOTION CLASSIFICATION' AND id > 0 ORDER BY description"
    Call LoadBox_wText(lstPromoCatTypeExcl, txtSQL$, 0, vALL)
    
    grdCustomer.Cols = 3
    grdCustomer.Rows = 2
    grdCustomer.ColWidth(0) = 0
    grdCustomer.ColWidth(1) = 1000
    grdCustomer.ColWidth(2) = 7500
    grdCustomer.RowHeight(1) = 0    'Always need one non fixed row in grid
    Call CLEARGrid(grdCustomer, "ID" & vbTab & "Customer Name")
    
    grdPackage.Cols = 3
    grdPackage.Rows = 2
    grdPackage.ColWidth(0) = 0
    grdPackage.ColWidth(1) = 1000
    grdPackage.ColWidth(2) = 7500
    grdPackage.RowHeight(1) = 0    'Always need one non fixed row in grid
    Call CLEARGrid(grdPackage, "ID" & vbTab & "Package Name")
    
    grdPromotion.Cols = 3
    grdPromotion.Rows = 2
    grdPromotion.ColWidth(0) = 0
    grdPromotion.ColWidth(1) = 1000
    grdPromotion.ColWidth(2) = 7500
    grdPromotion.RowHeight(1) = 0    'Always need one non fixed row in grid
    Call CLEARGrid(grdPromotion, "ID" & vbTab & "Promotion Name")
    
    cmdCustomer(0).enabled = False
    cmdPackage(0).enabled = False
    cmdPromotion(0).enabled = False
    
    Label10.Visible = (gSecureCode = "ISYS")
    chkIsActive.Visible = (gSecureCode = "ISYS")
    
End Sub

Private Sub PopulateForm()
Dim txtSQL$
Dim x As Integer
Dim Y As Integer
Dim StringArray()   As String
Dim aryCustomer() As String
Dim aryPackage() As String
Dim aryPromotion() As String

    If Trim(frmQantasLoyaltyModify.SelectedID) <> "0" Then ' Modify or Delete
        txtSQL$ = "SELECT  * FROM dbo.QFF_PointsCalculationMatrix where ID = " & Trim(frmQantasLoyaltyModify.SelectedID)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            RECSET(0).MoveFirst
            
            txtDescription = Trim(RECSET(0)("Description"))
            cmbCalcMethod.ListIndex = RECSET(0)("MatrixAction")
            txtCalcPoints = RECSET(0)("MatrixRate")
            txtBonusPoints = RECSET(0)("MatrixBonus")
            txtMinDays = RECSET(0)("TourMinDays")
            
            DTPickerBookingDateFrom = RECSET(0)("BookStartDate")
            DTPickerBookingDateTo = RECSET(0)("BookEndDate")
            DTPickerDepartDateFrom = RECSET(0)("DepartureStartDate")
            DTPickerDepartDateTo = RECSET(0)("DepartureEndDate")
            
            ' Save the original settings
            OriginalData.Currency = Trim(RECSET(0)("Currency"))
            OriginalData.Office = Trim(RECSET(0)("OfficeID"))
            OriginalData.Department = Trim(RECSET(0)("DepartmentID"))
            OriginalData.Customer = RECSET(0)("CustomerID")
            OriginalData.CustomerType = RECSET(0)("CustomerType")
            OriginalData.CustomerMarket = Trim(RECSET(0)("CustomerMarketID"))
            OriginalData.AgencyChain = Trim(RECSET(0)("AgencyChainCode"))
            OriginalData.AgentType = Trim(RECSET(0)("AgencyCode"))
            OriginalData.AgentSubType = Trim(RECSET(0)("AgencySubCode"))
            OriginalData.Package = Trim(RECSET(0)("PackageID"))
            OriginalData.brand = Trim(RECSET(0)("BrandID"))
            OriginalData.TourMarket = Trim(RECSET(0)("TourMarketID"))
            OriginalData.TourClass = Trim(RECSET(0)("TourClassificationID"))
            OriginalData.PackageType = Trim(RECSET(0)("PackageType"))
            OriginalData.CruiseType = Trim(RECSET(0)("CruiseType"))
            OriginalData.Promotion = Trim(RECSET(0)("PromotionID"))
            OriginalData.PromotionCategory = Trim(RECSET(0)("Excl_PromotionCategory"))
            OriginalData.PromotionCatType = Trim(RECSET(0)("Excl_PromotionCategoryType"))
            
            ' Set Currency
            If Trim(RECSET(0)("Currency")) = "" Or Trim(RECSET(0)("Currency")) = "0" Then
                lstCurrency.Selected(0) = True
            Else
                StringArray = Split(RECSET(0)("Currency"), ",")
                For Y = 1 To lstCurrency.ListCount - 1
                    For x = 0 To UBound(StringArray)
                        If Trim$(Split(lstCurrency.List(Y), "-")(0)) = StringArray(x) Then
                            lstCurrency.Selected(Y) = True
                        End If
                    Next x
                Next Y
            End If
            ' Set Office
            Call SetCommaCodes(lstOffice, OriginalData.Office)
            ' Set Department
            Call SetCommaCodes(lstDepartment, OriginalData.Department)
            ' Set Customer type
            Call SetCommaCodes(lstCustomerType, OriginalData.CustomerType)
            ' Set Customer market
            Call SetCommaCodes(lstCustomerMarket, OriginalData.CustomerMarket)
            ' Set Agency Chain
            Call SetCommaCodes(lstAgencyChain, OriginalData.AgencyChain)
            ' Set Agency Type
            Call SetCommaCodes(lstAgencyType, OriginalData.AgentType)
            ' Set Agency Sub Type
            Call SetCommaCodes(lstAgencySubType, OriginalData.AgentSubType)
            ' Set Brand
            Call SetCommaCodes(lstBrand, OriginalData.brand)
            ' Set Tour Market
            Call SetCommaCodes(lstTourMarket, OriginalData.TourMarket)
            ' Set Tour Classifications
            Call SetCommaCodes(lstTourClass, OriginalData.TourClass)
            ' Set Package Type
            Call SetCommaCodes(lstPackageType, OriginalData.PackageType)
            ' Set Cruise Type
            Call SetCommaCodes_wBlank(lstCruiseType, OriginalData.CruiseType)
            ' Set Promotion Category
            Call SetCommaCodes(lstPromoCategoryExcl, OriginalData.PromotionCategory)
             ' Set Promotion Category Type
            Call SetCommaCodes(lstPromoCatTypeExcl, OriginalData.PromotionCatType)
            
            ' SetCustomer
            If InStr(RECSET(0)("CustomerID"), ",") > 0 Then
                aryCustomer = Split(RECSET(0)("CustomerID"), ",")
            Else
                ReDim aryCustomer(0)
                aryCustomer(0) = RECSET(0)("CustomerID")
            End If
            For x = LBound(aryCustomer) To UBound(aryCustomer)
                If Val(aryCustomer(x)) > 0 Then
                    grdCustomer.AddItem ("" & vbTab & Val(aryCustomer(x)) & vbTab & "" & vbTab & "")
                    txtSQL$ = "SELECT name FROM dbo.customer (nolock) WHERE customer_id = " & Val(aryCustomer(x))
                    If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                        grdCustomer.TextMatrix(grdCustomer.Rows - 1, 2) = RECSET(1)("name")
                    End If
                End If
            Next x
            ' Set Package
            If InStr(RECSET(0)("PackageID"), ",") > 0 Then
                aryPackage = Split(RECSET(0)("PackageID"), ",")
            Else
                ReDim aryPackage(0)
                aryPackage(0) = RECSET(0)("PackageID")
            End If
            For x = LBound(aryPackage) To UBound(aryPackage)
                If Val(aryPackage(x)) > 0 Then
                    grdPackage.AddItem ("" & vbTab & Val(aryPackage(x)) & vbTab & "" & vbTab & "")
                    txtSQL$ = "SELECT pckg_description FROM dbo.package_header (nolock) WHERE package_id = " & Val(aryPackage(x))
                    If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                        grdPackage.TextMatrix(grdPackage.Rows - 1, 2) = RECSET(1)("pckg_description")
                    End If
                End If
            Next x
             ' SetPromotion
            If InStr(RECSET(0)("PromotionId"), ",") > 0 Then
                aryPromotion = Split(RECSET(0)("PromotionId"), ",")
            Else
                ReDim aryPromotion(0)
                aryPromotion(0) = RECSET(0)("PromotionId")
            End If
            For x = LBound(aryPromotion) To UBound(aryPromotion)
                If Val(aryPromotion(x)) > 0 Then
                    grdPromotion.AddItem ("" & vbTab & Val(aryPromotion(x)) & vbTab & "" & vbTab & "")
                    txtSQL$ = "SELECT description FROM dbo.promotion (nolock) WHERE promotion_number = " & Val(aryPromotion(x))
                    If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                        grdPromotion.TextMatrix(grdPromotion.Rows - 1, 2) = RECSET(1)("description")
                    End If
                End If
            Next x
            
            chkIsActive.Value = IIf(RECSET(0)("IsActive") = True, 1, 0)
        End If
        
        If gSecureCode <> "ISYS" And dateTime.Date >= DTPickerBookingDateFrom Then
            cmbCalcMethod.enabled = False
            txtCalcPoints.enabled = False
            txtBonusPoints.enabled = False
            txtMinDays.enabled = False
            DTPickerBookingDateFrom.enabled = False
            DTPickerDepartDateFrom.enabled = False
            fraCustomer.enabled = False
            cmdCustomer(1).enabled = False
            fraCustomerTypes.enabled = False
            lstCustomerType.enabled = False
            fraCustomerMarkets.enabled = False
            lstCustomerMarket.enabled = False
            fraAgencyChain.enabled = False
            lstAgencyChain.enabled = False
            fraAgencyType.enabled = False
            lstAgencyType.enabled = False
            fraAgencySubType.enabled = False
            lstAgencySubType.enabled = False
            fraPackage.enabled = False
            cmdPackage(1).enabled = False
            fraBrand.enabled = False
            lstBrand.enabled = False
            fraTourMarket.enabled = False
            lstTourMarket.enabled = False
            fraPackageType.enabled = False
            lstPackageType.enabled = False
            fraTourClass.enabled = False
            lstTourClass.enabled = False
            fraCurrency.enabled = False
            lstCurrency.enabled = False
            fraOffice.enabled = False
            lstOffice.enabled = False
            fraDepartment.enabled = False
            lstDepartment.enabled = False
            fraCruiseType.enabled = False
            lstCruiseType.enabled = False
            fraPromotion.enabled = False
            cmdPromotion(1).enabled = False
            fraPromoCategoryExcl.enabled = False
            lstPromoCategoryExcl.enabled = False
            fraPromoCatTypeExcl.enabled = False
            lstPromoCatTypeExcl.enabled = False
            If dateTime.Date > DTPickerBookingDateTo Then
                txtDescription.enabled = False
                DTPickerBookingDateTo.enabled = False
                DTPickerDepartDateTo.enabled = False
                prvModify = False
            End If
        End If
    Else
        ' New
        With OriginalData
            .Currency = ""
            .Office = ""
            .Department = ""
            .Customer = ""
            .CustomerType = ""
            .CustomerMarket = ""
            .AgencyChain = ""
            .AgentType = ""
            .AgentSubType = ""
            .Package = ""
            .brand = ""
            .TourMarket = ""
            .TourClass = ""
            .PackageType = ""
            .CruiseType = ""
            .Promotion = ""
            .PromotionCategory = ""
            .PromotionCatType = ""
        End With
        
        cmbCalcMethod.ListIndex = 0
        txtCalcPoints = 0
        txtBonusPoints = 0
        txtMinDays = 1

        Call SetCommaCodes(lstCurrency, "0")
        Call SetCommaCodes(lstOffice, "0")
        Call SetCommaCodes(lstDepartment, "0")
        Call SetCommaCodes(lstCustomerType, "0")
        Call SetCommaCodes(lstCustomerMarket, "0")
        Call SetCommaCodes(lstAgencyChain, "0")
        Call SetCommaCodes(lstAgencyType, "0")
        Call SetCommaCodes(lstAgencySubType, "0")
        Call SetCommaCodes(lstBrand, "0")
        Call SetCommaCodes(lstTourMarket, "0")
        Call SetCommaCodes(lstTourClass, "0")
        Call SetCommaCodes(lstPackageType, "0")
        'Call SetCommaCodes(lstCruiseType, "0")
        'Call SetCommaCodes(lstPromoCategoryExcl, "0")
        'Call SetCommaCodes(lstPromoCatTypeExcl, "0")

        chkIsActive = 1
    End If

    cmdSave.enabled = prvModify
    Loading = False
    
End Sub

Private Sub ToggleSelectAll(lstValues As ListBox)
Dim i As Integer
    
    If Not Loading Then
        Loading = True
        If lstValues.ListIndex = 0 Then
            For i = 1 To lstValues.ListCount - 1
                ' REMARKS: Invert selection
                ' lstValues.Selected(i) = lstValues.Selected(0)
                If lstValues.Selected(0) = True Then
                    lstValues.Selected(i) = False
                Else
                    lstValues.Selected(i) = lstValues.Selected(0)
                End If
                ' END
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

