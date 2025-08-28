VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmClubBenefitsModify 
   Caption         =   "Club Benefits Modify"
   ClientHeight    =   8625
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   10485
   LinkTopic       =   "Form1"
   ScaleHeight     =   8625
   ScaleWidth      =   10485
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox cmbSelectionType 
      Height          =   315
      Left            =   1680
      TabIndex        =   55
      Top             =   1680
      Width           =   3375
   End
   Begin VB.CheckBox chkUseCruiseDate 
      Alignment       =   1  'Right Justify
      Caption         =   "Use Cruise Date"
      Height          =   255
      Left            =   280
      TabIndex        =   54
      Top             =   2520
      Width           =   1575
   End
   Begin VB.Frame fraCustomer 
      Caption         =   "Customer"
      Height          =   4215
      Left            =   360
      TabIndex        =   49
      Top             =   3480
      Width           =   9735
      Begin VB.ComboBox cmbCustomer 
         Height          =   315
         Left            =   120
         TabIndex        =   53
         Top             =   240
         Width           =   6630
      End
      Begin VB.CommandButton cmdCustomer 
         Caption         =   "Add"
         Height          =   315
         Index           =   0
         Left            =   7560
         TabIndex        =   51
         Top             =   240
         Width           =   885
      End
      Begin VB.CommandButton cmdCustomer 
         Caption         =   "Delete"
         Height          =   315
         Index           =   1
         Left            =   8685
         TabIndex        =   50
         Top             =   240
         Width           =   885
      End
      Begin MSFlexGridLib.MSFlexGrid grdCustomer 
         Height          =   3360
         Left            =   120
         TabIndex        =   52
         Top             =   720
         Width           =   9480
         _ExtentX        =   16722
         _ExtentY        =   5927
         _Version        =   393216
         SelectionMode   =   1
      End
   End
   Begin VB.Frame fraPackage 
      Caption         =   "Package"
      Height          =   4215
      Left            =   360
      TabIndex        =   44
      Top             =   3480
      Width           =   9735
      Begin VB.ComboBox cmbPackage 
         Height          =   315
         Left            =   150
         TabIndex        =   47
         Top             =   240
         Width           =   6630
      End
      Begin VB.CommandButton cmdPackage 
         Caption         =   "Delete"
         Height          =   315
         Index           =   1
         Left            =   8685
         TabIndex        =   46
         Top             =   240
         Width           =   885
      End
      Begin VB.CommandButton cmdPackage 
         Caption         =   "Add"
         Height          =   315
         Index           =   0
         Left            =   7560
         TabIndex        =   45
         Top             =   240
         Width           =   885
      End
      Begin MSFlexGridLib.MSFlexGrid grdPackage 
         Height          =   3360
         Left            =   120
         TabIndex        =   48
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
      TabIndex        =   42
      Top             =   3480
      Width           =   9735
      Begin VB.ListBox lstAgencySubType 
         Columns         =   2
         Height          =   3885
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   43
         Top             =   240
         Width           =   9495
      End
   End
   Begin VB.Frame fraAgencyType 
      Caption         =   "Agency Type"
      Height          =   4215
      Left            =   360
      TabIndex        =   40
      Top             =   3480
      Width           =   9735
      Begin VB.ListBox lstAgencyType 
         Columns         =   2
         Height          =   3885
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   41
         Top             =   240
         Width           =   9495
      End
   End
   Begin VB.Frame fraAgencyChain 
      Caption         =   "Agency Chain"
      Height          =   4215
      Left            =   360
      TabIndex        =   38
      Top             =   3480
      Width           =   9735
      Begin VB.ListBox lstAgencyChain 
         Columns         =   2
         Height          =   3885
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   39
         Top             =   240
         Width           =   9495
      End
   End
   Begin VB.Frame fraDepartment 
      Caption         =   "Department"
      Height          =   4215
      Left            =   360
      TabIndex        =   36
      Top             =   3480
      Width           =   9735
      Begin VB.ListBox lstDepartment 
         Columns         =   2
         Height          =   3885
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   37
         Top             =   240
         Width           =   9495
      End
   End
   Begin VB.Frame fraOffice 
      Caption         =   "Office"
      Height          =   4215
      Left            =   360
      TabIndex        =   34
      Top             =   3480
      Width           =   9735
      Begin VB.ListBox lstOffice 
         Columns         =   2
         Height          =   3885
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   35
         Top             =   240
         Width           =   9495
      End
   End
   Begin VB.Frame fraCustomerMarkets 
      Caption         =   "Customer Markets"
      Height          =   4215
      Left            =   360
      TabIndex        =   32
      Top             =   3480
      Width           =   9735
      Begin VB.ListBox lstCustomerMarket 
         Columns         =   2
         Height          =   3885
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   33
         Top             =   240
         Width           =   9495
      End
   End
   Begin VB.Frame fraCustomerTypes 
      Caption         =   "Customer Types"
      Height          =   4215
      Left            =   360
      TabIndex        =   30
      Top             =   3480
      Width           =   9735
      Begin VB.ListBox lstCustomerType 
         Columns         =   2
         Height          =   3885
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   31
         Top             =   240
         Width           =   9495
      End
   End
   Begin VB.Frame fraTourClass 
      Caption         =   "Tour Class"
      Height          =   4215
      Left            =   360
      TabIndex        =   28
      Top             =   3480
      Width           =   9735
      Begin VB.ListBox lstTourClass 
         Columns         =   2
         Height          =   3885
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   29
         Top             =   240
         Width           =   9495
      End
   End
   Begin VB.Frame fraTourMarket 
      Caption         =   "Tour Market"
      Height          =   4215
      Left            =   360
      TabIndex        =   26
      Top             =   3480
      Width           =   9735
      Begin VB.ListBox lstTourMarket 
         Columns         =   2
         Height          =   3885
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   27
         Top             =   240
         Width           =   9735
      End
   End
   Begin VB.Frame fraPackageType 
      Caption         =   "Package Type"
      Height          =   4215
      Left            =   360
      TabIndex        =   24
      Top             =   3480
      Width           =   9735
      Begin VB.ListBox lstPackageType 
         Columns         =   2
         Height          =   3885
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   25
         Top             =   240
         Width           =   9495
      End
   End
   Begin VB.Frame fraBrand 
      Caption         =   "Brand"
      Height          =   4215
      Left            =   360
      TabIndex        =   22
      Top             =   3480
      Width           =   9735
      Begin VB.ListBox lstBrand 
         Columns         =   2
         Height          =   3885
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   23
         Top             =   240
         Width           =   9495
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   495
      Left            =   9120
      TabIndex        =   20
      Top             =   8040
      Width           =   1215
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "Save"
      Height          =   495
      Left            =   7680
      TabIndex        =   19
      Top             =   8040
      Width           =   1215
   End
   Begin VB.TextBox txtMinDays 
      Height          =   285
      Left            =   1680
      TabIndex        =   18
      Top             =   2160
      Width           =   615
   End
   Begin VB.Frame Frame2 
      Caption         =   "Departure Date"
      Height          =   975
      Left            =   5400
      TabIndex        =   12
      Top             =   1800
      Width           =   4695
      Begin MSComCtl2.DTPicker DTPickerDepartDateFrom 
         Height          =   375
         Left            =   840
         TabIndex        =   13
         Top             =   360
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
         _Version        =   393216
         Format          =   77463553
         CurrentDate     =   42908
      End
      Begin MSComCtl2.DTPicker DTPickerDepartDateTo 
         Height          =   375
         Left            =   2880
         TabIndex        =   14
         Top             =   360
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
         _Version        =   393216
         Format          =   77463553
         CurrentDate     =   42908
      End
      Begin VB.Label Label8 
         Caption         =   "From"
         Height          =   255
         Left            =   240
         TabIndex        =   16
         Top             =   405
         Width           =   615
      End
      Begin VB.Label Label7 
         Caption         =   "To"
         Height          =   255
         Left            =   2520
         TabIndex        =   15
         Top             =   405
         Width           =   735
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Booking Date"
      Height          =   975
      Left            =   5400
      TabIndex        =   7
      Top             =   720
      Width           =   4695
      Begin MSComCtl2.DTPicker DTPickerBookingDateTo 
         Height          =   375
         Left            =   2880
         TabIndex        =   11
         Top             =   360
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
         _Version        =   393216
         Format          =   77463553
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
         Format          =   77463553
         CurrentDate     =   42908
      End
      Begin VB.Label Label6 
         Caption         =   "To"
         Height          =   255
         Left            =   2520
         TabIndex        =   10
         Top             =   405
         Width           =   735
      End
      Begin VB.Label Label5 
         Caption         =   "From"
         Height          =   255
         Left            =   240
         TabIndex        =   8
         Top             =   405
         Width           =   615
      End
   End
   Begin VB.ComboBox cmbBenefitType 
      Height          =   315
      Left            =   1680
      TabIndex        =   6
      Top             =   1200
      Width           =   3375
   End
   Begin VB.ComboBox cmbTierLevel 
      Height          =   315
      Left            =   1680
      TabIndex        =   5
      Top             =   720
      Width           =   3375
   End
   Begin VB.ComboBox cmbContract 
      Height          =   315
      Left            =   1680
      TabIndex        =   0
      Top             =   240
      Width           =   8415
   End
   Begin MSComctlLib.TabStrip tabInvoice 
      Height          =   4815
      Left            =   120
      TabIndex        =   21
      Top             =   3000
      Width           =   10215
      _ExtentX        =   18018
      _ExtentY        =   8493
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   13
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
            Caption         =   "Office"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab13 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Department"
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin VB.Label Label9 
      Caption         =   " Tour Min days "
      Height          =   255
      Left            =   360
      TabIndex        =   17
      Top             =   2160
      Width           =   1215
   End
   Begin VB.Label Label4 
      Caption         =   "Selection Type"
      Height          =   255
      Left            =   360
      TabIndex        =   4
      Top             =   1680
      Width           =   1215
   End
   Begin VB.Label Label3 
      Caption         =   "Benefit Type "
      Height          =   255
      Left            =   480
      TabIndex        =   3
      Top             =   1200
      Width           =   1095
   End
   Begin VB.Label Label2 
      Caption         =   "Tier Level "
      Height          =   375
      Left            =   720
      TabIndex        =   2
      Top             =   720
      Width           =   855
   End
   Begin VB.Label Label1 
      Caption         =   "Contract"
      Height          =   255
      Left            =   840
      TabIndex        =   1
      Top             =   240
      Width           =   735
   End
End
Attribute VB_Name = "frmClubBenefitsModify"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading             As Boolean
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean
Dim gPreviousIndex      As Integer

' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long
' kt-mod APP-5177 2017-06-28 Club Benefits - Odyssey Admin Maintenance Screen
' kt-mod APP-5423 2017-07-24 Deleting Tier Benefit Contract Records
Private Type InitialData
    Customer As String
    CustomerType As String
    CustomerMarket As String
    AgencyChain As String
    AgentType As String
    AgentSubType As String
    Package As String
    brand As String
    TourMarket As String
    TourClass As String
    PackageType As String
    Office As String
    Department As String
End Type
Dim OriginalData As InitialData


Private Sub cmbContract_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        cmbContract_LostFocus
        Exit Sub
    End If
    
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

Private Sub cmbContract_LostFocus()

Dim x As Integer
Dim sTemp   As String

    If cmbContract.ListIndex = -1 And Trim(cmbContract.Text) <> "" Then
        sTemp = cmbContract.Text
        For x = 0 To cmbContract.ListCount - 1
            cmbContract.ListIndex = x
            If Val(mId(cmbContract.Text, 1, InStr(1, cmbContract.Text, "-") - 2)) = sTemp Then
                Exit For
            End If
        Next x
    End If
End Sub

Private Sub cmdCancel_Click()

    Unload Me
    
End Sub

'Private Sub cmdDelete_Click()
'
'Dim txtSQL$
'
'Dim iB   As Integer
'
'    If MsgBox("Are you sure you want to DELETE this record", vbYesNo, GetAppTitle) = vbNo Then Exit Sub
'
'    txtSQL$ = "DELETE FROM CMO_ClubTierLevelBenefits WHERE ID = " & Trim(frmClubBenefitsModify.Tag)
'    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
'        iB = MsgBox("Record could not be deleted", vbCritical, GetAppTitle)
'    End If
'    Unload frmClubBenefitsModify
'
'End Sub

Private Sub cmdSave_Click()

Dim txtSQL$
Dim txtArray As String
Dim x
Dim iB      As Integer
    
    ' Validate user has valid selections
    
    GetCommaCodes lstCustomerType, txtArray
    If Trim(txtArray) = "" Then
        iB = MsgBox("No Customer Types selected", vbCritical, GetAppTitle)
        Exit Sub
    End If
    
    GetCommaCodes lstCustomerMarket, txtArray
    If Trim(txtArray) = "" Then
        iB = MsgBox("No Customer Markets selected", vbCritical, GetAppTitle)
        Exit Sub
    End If
    GetCommaCodes lstBrand, txtArray
    If Trim(txtArray) = "" Then
        iB = MsgBox("No Brands selected", vbCritical, GetAppTitle)
        Exit Sub
    End If
    GetCommaCodes lstPackageType, txtArray
    If Trim(txtArray) = "" Then
        iB = MsgBox("No Packages Types selected", vbCritical, GetAppTitle)
        Exit Sub
    End If
    GetCommaCodes lstTourMarket, txtArray
    If Trim(txtArray) = "" Then
        iB = MsgBox("No Tour Markets selected", vbCritical, GetAppTitle)
        Exit Sub
    End If

    GetCommaCodes lstAgencyChain, txtArray
    If Trim(txtArray) = "" Then
        iB = MsgBox("No Agency Chains selected", vbCritical, GetAppTitle)
        Exit Sub
    End If
    GetCommaCodes lstAgencyType, txtArray
    If Trim(txtArray) = "" Then
        iB = MsgBox("No Agency Types selected", vbCritical, GetAppTitle)
        Exit Sub
    End If
    GetCommaCodes lstAgencySubType, txtArray
    If Trim(txtArray) = "" Then
        iB = MsgBox("No Agency Sub Types selected", vbCritical, GetAppTitle)
        Exit Sub
    End If
    GetCommaCodes lstOffice, txtArray
    If Trim(txtArray) = "" Then
        iB = MsgBox("No Office selected", vbCritical, GetAppTitle)
        Exit Sub
    End If
    GetCommaCodes lstDepartment, txtArray
    If Trim(txtArray) = "" Then
        iB = MsgBox("No Departments selected", vbCritical, GetAppTitle)
        Exit Sub
    End If
    GetCommaCodes lstTourClass, txtArray
    If Trim(txtArray) = "" Then
        iB = MsgBox("No Tour Classifications selected", vbCritical, GetAppTitle)
        Exit Sub
    End If
    
    If cmbContract.ListIndex = -1 Then
        iB = MsgBox("You must select a Contract", vbCritical, GetAppTitle)
        Exit Sub
    End If
    If cmbTierLevel.ListIndex = -1 Then
        iB = MsgBox("You must select a Tier Level", vbCritical, GetAppTitle)
        Exit Sub
    End If
    If cmbBenefitType.ListIndex = -1 Then
        iB = MsgBox("You must select a Benefit Type", vbCritical, GetAppTitle)
        Exit Sub
    End If
    If cmbSelectionType.ListIndex = -1 Then
        iB = MsgBox("You must select a Selection Type", vbCritical, GetAppTitle)
        Exit Sub
    End If
       
    If grdPackage.Rows > grdPackage.FixedRows + 1 Then
        lstBrand.Selected(0) = True
        lstPackageType.Selected(0) = True
        lstTourMarket.Selected(0) = True
        lstTourClass.Selected(0) = True
    End If
    
    If grdCustomer.Rows > grdCustomer.FixedRows + 1 Then
        lstCustomerType.Selected(0) = True
        lstCustomerMarket.Selected(0) = True
        lstAgencyChain.Selected(0) = True
        lstAgencyType.Selected(0) = True
        lstAgencySubType.Selected(0) = True
    End If
    
    If Trim(frmClubBenefitsModify.Tag) = "" Or Trim(frmClubBenefitsModify.Tag) = "0" Then
        ' New
        txtSQL$ = "Insert into CMO_ClubTierLevelBenefits (ContractId,TierLevel,BenefitType,SelectionType,CustomerMarketId,BrandId,PackageType,TourMarketId, "
        txtSQL$ = txtSQL$ & "TourClassificationId,TourMinDays,BookStartDate,BookEndDate,DepartureStartDate,DepartureEndDate,CustomerID, CustomerType, "
        txtSQL$ = txtSQL$ & "AgencyChainCode, AgencyCode, AgencySubCode, PackageID, OfficeID, DepartmentID, UseCruiseDate) values ("
        txtSQL$ = txtSQL$ & Val(mId(cmbContract.Text, 1, InStr(1, cmbContract.Text, "-") - 2)) & ", "
        txtSQL$ = txtSQL$ & "'" & Trim(cmbTierLevel.Text) & "', "
        txtSQL$ = txtSQL$ & "'" & Trim(cmbBenefitType.Text) & "', "
        txtSQL$ = txtSQL$ & "'" & Trim(cmbSelectionType.Text) & "', "
        
        ' Customer Market
        txtArray = ""
        GetCommaCodes lstCustomerMarket, txtArray
        txtSQL$ = txtSQL$ & "'" & Trim(txtArray) & "', "
        
        ' Brand
        txtArray = ""
        GetCommaCodes lstBrand, txtArray
        txtSQL$ = txtSQL$ & "'" & Trim(txtArray) & "', "
    
        ' Package Type
        txtArray = ""
        GetCommaCodes lstPackageType, txtArray
        txtSQL$ = txtSQL$ & "'" & Trim(txtArray) & "', "
        
        ' Tour Market
        txtArray = ""
        GetCommaCodes lstTourMarket, txtArray
        txtSQL$ = txtSQL$ & "'" & Trim(txtArray) & "', "
        
        ' Tour Class
        txtArray = ""
        GetCommaCodes lstTourClass, txtArray
        txtSQL$ = txtSQL$ & "'" & Trim(txtArray) & "', "
           
        txtSQL$ = txtSQL$ & Val(txtMinDays.Text) & ", "
        txtSQL$ = txtSQL$ & "'" & Format(DTPickerBookingDateFrom.Value, "DD MMM YYYY") & "', "
        txtSQL$ = txtSQL$ & "'" & Format(DTPickerBookingDateTo.Value, "DD MMM YYYY") & "', "
        txtSQL$ = txtSQL$ & "'" & Format(DTPickerDepartDateFrom.Value, "DD MMM YYYY") & "', "
        txtSQL$ = txtSQL$ & "'" & Format(DTPickerDepartDateTo.Value, "DD MMM YYYY") & "', "
        
        ' Customer ID
        txtArray = ""
        GetCommaCodesFromGrid grdCustomer, txtArray
        txtSQL$ = txtSQL$ & "'" & Trim(txtArray) & "', "
        
        ' Customer Type
        txtArray = ""
        GetCommaCodes lstCustomerType, txtArray
        txtSQL$ = txtSQL$ & "'" & Trim(txtArray) & "', "
        
        ' Agency Chain
        txtArray = ""
        GetCommaCodes lstAgencyChain, txtArray
        txtSQL$ = txtSQL$ & "'" & Trim(txtArray) & "', "
        
        ' Agency Type Code
        txtArray = ""
        GetCommaCodes lstAgencyType, txtArray
        txtSQL$ = txtSQL$ & "'" & Trim(txtArray) & "', "
        
        ' Agency Sub Type
        txtArray = ""
        GetCommaCodes lstAgencySubType, txtArray
        txtSQL$ = txtSQL$ & "'" & Trim(txtArray) & "', "
        
         ' Package ID
        txtArray = ""
        GetCommaCodesFromGrid grdPackage, txtArray
        txtSQL$ = txtSQL$ & "'" & Trim(txtArray) & "', "
        
         ' Office
        txtArray = ""
        GetCommaCodes lstOffice, txtArray
        txtSQL$ = txtSQL$ & "'" & Trim(txtArray) & "', "
        
         ' Department
        txtArray = ""
        GetCommaCodes lstDepartment, txtArray
        txtSQL$ = txtSQL$ & "'" & Trim(txtArray) & "', "
        
         ' Use Cruise date
         txtSQL$ = txtSQL$ & chkUseCruiseDate.Value & ")"
         
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            iB = MsgBox(" Unable to Save record - " & Err.Description, vbCritical, GetAppTitle)
        Else
            iB = MsgBox(" Your data has been successfully saved", vbInformation, GetAppTitle)
        End If
        
    Else
        ' Modify
        txtSQL$ = "Update CMO_ClubTierLevelBenefits set contractID = " & Val(mId(cmbContract.Text, 1, InStr(1, cmbContract.Text, "-") - 2)) & ", "
        txtSQL$ = txtSQL$ & "TierLevel = '" & Trim(cmbTierLevel.Text) & "', "
        txtSQL$ = txtSQL$ & "BenefitType = '" & Trim(cmbBenefitType.Text) & "', "
        txtSQL$ = txtSQL$ & "SelectionType = '" & Trim(cmbSelectionType.Text) & "', "
        GetCommaCodes lstCustomerMarket, txtArray
        txtSQL$ = txtSQL$ & "CustomerMarketId = '" & Trim(txtArray) & "', "
        GetCommaCodes lstBrand, txtArray
        txtSQL$ = txtSQL$ & "BrandId = '" & Trim(txtArray) & "', "
         GetCommaCodes lstPackageType, txtArray
        txtSQL$ = txtSQL$ & "PackageType = '" & Trim(txtArray) & "', "
        GetCommaCodes lstTourMarket, txtArray
        txtSQL$ = txtSQL$ & "TourMarketId = '" & Trim(txtArray) & "', "
        GetCommaCodes lstTourClass, txtArray
        txtSQL$ = txtSQL$ & "TourClassificationId = '" & Trim(txtArray) & "', "
        txtSQL$ = txtSQL$ & "TourMinDays = " & Val(txtMinDays.Text) & ", "
        txtSQL$ = txtSQL$ & "BookStartDate = '" & Format(DTPickerBookingDateFrom.Value, "DD MMM YYYY") & "', "
        txtSQL$ = txtSQL$ & "BookEndDate = '" & Format(DTPickerBookingDateTo.Value, "DD MMM YYYY") & "', "
        txtSQL$ = txtSQL$ & "DepartureStartDate = '" & Format(DTPickerDepartDateFrom.Value, "DD MMM YYYY") & "', "
        txtSQL$ = txtSQL$ & "DepartureEndDate = '" & Format(DTPickerDepartDateTo.Value, "DD MMM YYYY") & "', "
        GetCommaCodesFromGrid grdCustomer, txtArray
        txtSQL$ = txtSQL$ & "CustomerId = '" & Trim(txtArray) & "', "
        GetCommaCodes lstCustomerType, txtArray
        txtSQL$ = txtSQL$ & "CustomerType = '" & Trim(txtArray) & "', "
        GetCommaCodes lstAgencyChain, txtArray
        txtSQL$ = txtSQL$ & "AgencyChainCode = '" & Trim(txtArray) & "', "
        GetCommaCodes lstAgencyType, txtArray
        txtSQL$ = txtSQL$ & "AgencyCode = '" & Trim(txtArray) & "', "
        GetCommaCodes lstAgencySubType, txtArray
        txtSQL$ = txtSQL$ & "AgencySubCode = '" & Trim(txtArray) & "', "
        GetCommaCodesFromGrid grdPackage, txtArray
        txtSQL$ = txtSQL$ & "PackageId = '" & Trim(txtArray) & "', "
        GetCommaCodes lstOffice, txtArray
        txtSQL$ = txtSQL$ & "OfficeID = '" & Trim(txtArray) & "', "
        GetCommaCodes lstDepartment, txtArray
        txtSQL$ = txtSQL$ & "DepartmentID = '" & Trim(txtArray) & "', "
         ' Use Cruise date
        txtSQL$ = txtSQL$ & "UseCruiseDate = " & chkUseCruiseDate.Value
        txtSQL$ = txtSQL$ & " where id = " & Trim(frmClubBenefitsModify.Tag)
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            iB = MsgBox(" Unable to Modify record - " & Err.Description, vbCritical, GetAppTitle)
        Else
            iB = MsgBox(" Your data has been successfully updated", vbInformation, GetAppTitle)
        End If
    End If
    
    Unload Me
    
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



Private Sub DTPickerBookingDateFrom_Change()

    DTPickerBookingDateTo.Value = DTPickerBookingDateFrom.Value
    
End Sub

Private Sub DTPickerDepartDateFrom_Change()

    DTPickerDepartDateTo.Value = DTPickerDepartDateFrom.Value
    
End Sub

Private Sub Form_Activate()

    On Error Resume Next
'    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
'    If Not prvRead Then
'        Unload Me
'        Exit Sub
'    End If
' APP-5423 Start
    prvModify = True
    prvRead = True
    prvDelete = True
' APP-5423 Finish

    'If Val(Me.Tag) <> 0 Then prvModify = True
    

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
Private Sub LoadForm()

Dim txtSQL$

    Loading = True
    
    ' Load Contracts
    cmbContract.clear
    'RECSET(0).Close
    'txtSQL$ = "select contract_id, description from contract where contract_id in (select distinct contract_id from contract_detail where room_type_id = 463) order by contract_id"
    txtSQL$ = "select distinct c.contract_id, c.description from contract c join contract_detail cd on c.contract_id = cd.contract_id where cd.room_type_id in (463,497,505) order by c.contract_id"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        Do Until RECSET(0).EOF
            cmbContract.AddItem RECSET(0)("Contract_id") & " - " & RECSET(0)("description")
            RECSET(0).MoveNext
        Loop
    End If
    
    ' Load Tier Levels
    cmbTierLevel.clear
    txtSQL$ = "select Name from CMO_ClubTierLevels"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        Do Until RECSET(0).EOF
            cmbTierLevel.AddItem RECSET(0)("Name")
            RECSET(0).MoveNext
        Loop
    End If
    
    ' Load Befinit Type
    cmbBenefitType.clear
    cmbBenefitType.AddItem "Booking"
    cmbBenefitType.AddItem "Passenger"

    'Load Selection Type
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'CMOSELECTIONTYPE' AND id > 0 ORDER BY description"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        Do Until RECSET(0).EOF
            cmbSelectionType.AddItem RECSET(0)("description")
            RECSET(0).MoveNext
        Loop
    End If
    
    ' Load Selection Type
'    cmbSelectionType.clear
'    cmbSelectionType.AddItem "Single"
'    cmbSelectionType.AddItem "Option"
'    cmbSelectionType.AddItem "Option2"
'    cmbSelectionType.AddItem "Option3"
'    cmbSelectionType.AddItem "Option4"
    
    DTPickerBookingDateFrom = Now
    DTPickerBookingDateTo = Now
    DTPickerDepartDateFrom = Now
    DTPickerDepartDateTo = Now
        
    'Load Brand
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'BRAND TYPE' AND id > 0 ORDER BY description"
    Call LoadBox_wText(lstBrand, txtSQL$, 0, vALL)
         
    'Load Package Type
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'PACKAGE TYPE' AND id > 0 ORDER BY description"
    Call LoadBox_wText(lstPackageType, txtSQL$, 0, vALL)
'
    'Load Tour Market
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'TOUR MARKET TYPE' AND id > 0  ORDER BY description"
    Call LoadBox_wText(lstTourMarket, txtSQL$, 0, vALL)
'
    'Load Tour Classification & Exclude
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'TOUR CLASSIFICATION TYPE' AND id > 0 ORDER BY description"
    Call LoadBox_wText(lstTourClass, txtSQL$, 0, vALL)
'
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
    txtSQL$ = "SELECT department_id, office_name + ' - ' + department FROM dbo.department LEFT JOIN dbo.office ON department.office_id = office.office_id" & _
        " ORDER BY office_name, department"
    'txtSQL$ = "SELECT department_id, department FROM dbo.department (nolock) ORDER BY department"
    Call LoadBox_wText(lstDepartment, txtSQL$, 0, vALL)
    
    'Load Agency Chain
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'AGENCY CHAIN' AND id > 0 ORDER BY description"
    Call LoadBox_wText(lstAgencyChain, txtSQL$, 0, vALL)
    
     'Load Agency Type
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'AGENT TYPE' AND id > 0 ORDER BY description"
    Call LoadBox_wText(lstAgencyType, txtSQL$, 0, vALL)
    
    'Load Agency Sub Type
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'AGENT SUB TYPE' AND id > 0 ORDER BY description"
    Call LoadBox_wText(lstAgencySubType, txtSQL$, 0, vALL)
    
    grdPackage.Cols = 3
    grdPackage.Rows = 2
    grdPackage.ColWidth(0) = 0
    grdPackage.ColWidth(1) = 1000
    grdPackage.ColWidth(2) = 7500
    grdPackage.RowHeight(1) = 0    'Always need one non fixed row in grid
    Call CLEARGrid(grdPackage, "ID" & vbTab & "Package Name")
    
    grdCustomer.Cols = 3
    grdCustomer.Rows = 2
    grdCustomer.ColWidth(0) = 0
    grdCustomer.ColWidth(1) = 1000
    grdCustomer.ColWidth(2) = 7500
    grdCustomer.RowHeight(1) = 0    'Always need one non fixed row in grid
    Call CLEARGrid(grdCustomer, "ID" & vbTab & "Customer Name")
    
    
    cmdCustomer(0).enabled = False
    cmdPackage(0).enabled = False
End Sub
Private Sub PopulateForm()

Dim txtSQL$
Dim x As Integer
Dim Y As Integer
Dim StringArray()   As String
Dim aryPackage() As String
Dim aryCustomer() As String

    If Trim(frmClubBenefitsModify.Tag) <> "0" Then ' Modify or Delete
        txtSQL$ = "SELECT  * FROM dbo.CMO_ClubTierLevelBenefits where ID = " & Trim(frmClubBenefitsModify.Tag)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            RECSET(0).MoveFirst
            ' Set the contract
            For x = 0 To cmbContract.ListCount - 1
                cmbContract.ListIndex = x
                If Val(mId(cmbContract.Text, 1, InStr(1, cmbContract.Text, "-") - 2)) = RECSET(0)("Contractid") Then
                    Exit For
                End If
            Next x
            ' Set the Tier Level
            For x = 0 To cmbTierLevel.ListCount - 1
                cmbTierLevel.ListIndex = x
                If cmbTierLevel.Text = RECSET(0)("TierLevel") Then
                    Exit For
                End If
            Next x
            ' Set the Benefit Type
            If RECSET(0)("BenefitType") = "Booking" Then
                cmbBenefitType.ListIndex = 0
            Else
                cmbBenefitType.ListIndex = 1
            End If
            ' Set the Selection Type
            For x = 0 To cmbSelectionType.ListCount - 1
                cmbSelectionType.ListIndex = x
                If cmbSelectionType.Text = RECSET(0)("SelectionType") Then
                    Exit For
                End If
            Next x
            txtMinDays = RECSET(0)("TourMinDays")
            DTPickerBookingDateFrom = RECSET(0)("BookStartDate")
            DTPickerBookingDateTo = RECSET(0)("BookEndDate")
            DTPickerDepartDateFrom = RECSET(0)("DepartureStartDate")
            DTPickerDepartDateTo = RECSET(0)("DepartureEndDate")
            
            ' Save the original settings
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
            OriginalData.Office = Trim(RECSET(0)("OfficeID"))
            OriginalData.Department = Trim(RECSET(0)("DepartmentID"))
            
            ' Set Customer market
            If Trim(RECSET(0)("CustomerMarketID")) = "" Or Trim(RECSET(0)("CustomerMarketID")) = "0" Then
                lstCustomerMarket.Selected(0) = True
            Else
                StringArray = Split(RECSET(0)("CustomerMarketID"), ",")
                For Y = 1 To lstCustomerMarket.ListCount - 1
                    For x = 0 To UBound(StringArray)
                        If lstCustomerMarket.ItemData(Y) = StringArray(x) Then
                            lstCustomerMarket.Selected(Y) = True
                        End If
                    Next x
                Next Y
            End If
 
            ' Set Brand
           If Trim(RECSET(0)("BrandID")) = "" Or Trim(RECSET(0)("BrandID")) = "0" Then
                lstBrand.Selected(0) = True
            Else
                StringArray = Split(RECSET(0)("BrandID"), ",")
                For Y = 1 To lstBrand.ListCount - 1
                    For x = 0 To UBound(StringArray)
                        If lstBrand.ItemData(Y) = StringArray(x) Then
                            lstBrand.Selected(Y) = True
                        End If
                    Next x
                Next Y
            End If
            
            ' Set Tour Market
           If Trim(RECSET(0)("TourMarketID")) = "" Or Trim(RECSET(0)("TourMarketID")) = "0" Then
                lstTourMarket.Selected(0) = True
            Else
                StringArray = Split(RECSET(0)("TourMarketID"), ",")
                For Y = 1 To lstTourMarket.ListCount - 1
                    For x = 0 To UBound(StringArray)
                        If lstTourMarket.ItemData(Y) = StringArray(x) Then
                            lstTourMarket.Selected(Y) = True
                        End If
                    Next x
                Next Y
            End If
            ' Set Tour Classifications
            'lstTourClass.Selected(0) = False
           If Trim(RECSET(0)("TourClassificationID")) = "" Or Trim(RECSET(0)("TourClassificationID")) = "0" Then
                lstTourClass.Selected(0) = True
            Else
                StringArray = Split(RECSET(0)("TourClassificationID"), ",")
                For Y = 1 To lstTourClass.ListCount - 1
                    For x = 0 To UBound(StringArray)
                        If lstTourClass.ItemData(Y) = StringArray(x) Then
                            lstTourClass.Selected(Y) = True
                        End If
                    Next x
                Next Y
            End If
            'lstTourClass.ListIndex = 0
             ' Set Package Type
           If Trim(RECSET(0)("PackageType")) = "" Or Trim(RECSET(0)("PackageType")) = "0" Then
                lstPackageType.Selected(0) = True
            Else
                StringArray = Split(RECSET(0)("PackageType"), ",")
                For Y = 1 To lstPackageType.ListCount - 1
                    For x = 0 To UBound(StringArray)
                        If lstPackageType.ItemData(Y) = StringArray(x) Then
                            lstPackageType.Selected(Y) = True
                        End If
                    Next x
                Next Y
            End If
            ' Set Customer type
            If Trim(RECSET(0)("CustomerType")) = "" Or Trim(RECSET(0)("CustomerType")) = "0" Then
                lstCustomerType.Selected(0) = True
            Else
                StringArray = Split(RECSET(0)("CustomerType"), ",")
                For Y = 1 To lstCustomerType.ListCount - 1
                    For x = 0 To UBound(StringArray)
                        If lstCustomerType.ItemData(Y) = StringArray(x) Then
                            lstCustomerType.Selected(Y) = True
                        End If
                    Next x
                Next Y
            End If
            ' Set Agency Chain
            If Trim(RECSET(0)("AgencyChainCode")) = "" Or Trim(RECSET(0)("AgencyChainCode")) = "0" Then
                lstAgencyChain.Selected(0) = True
            Else
                StringArray = Split(RECSET(0)("AgencyChainCode"), ",")
                For Y = 1 To lstAgencyChain.ListCount - 1
                    For x = 0 To UBound(StringArray)
                        If lstAgencyChain.ItemData(Y) = StringArray(x) Then
                            lstAgencyChain.Selected(Y) = True
                        End If
                    Next x
                Next Y
            End If
            ' Set Agency Type
            If Trim(RECSET(0)("AgencyCode")) = "" Or Trim(RECSET(0)("AgencyCode")) = "0" Then
                lstAgencyType.Selected(0) = True
            Else
                StringArray = Split(RECSET(0)("AgencyCode"), ",")
                For Y = 1 To lstAgencyType.ListCount - 1
                    For x = 0 To UBound(StringArray)
                        If lstAgencyType.ItemData(Y) = StringArray(x) Then
                            lstAgencyType.Selected(Y) = True
                        End If
                    Next x
                Next Y
            End If
            ' Set Agency Sub Type
            If Trim(RECSET(0)("AgencySubCode")) = "" Or Trim(RECSET(0)("AgencySubCode")) = "0" Then
                lstAgencySubType.Selected(0) = True
            Else
                StringArray = Split(RECSET(0)("AgencySubCode"), ",")
                For Y = 1 To lstAgencySubType.ListCount - 1
                    For x = 0 To UBound(StringArray)
                        If lstAgencySubType.ItemData(Y) = StringArray(x) Then
                            lstAgencySubType.Selected(Y) = True
                        End If
                    Next x
                Next Y
            End If
            ' Set Office
            If Trim(RECSET(0)("OfficeID")) = "" Or Trim(RECSET(0)("OfficeID")) = "0" Then
                lstOffice.Selected(0) = True
            Else
                StringArray = Split(RECSET(0)("OfficeID"), ",")
                For Y = 1 To lstOffice.ListCount - 1
                    For x = 0 To UBound(StringArray)
                        If lstOffice.ItemData(Y) = StringArray(x) Then
                            lstOffice.Selected(Y) = True
                        End If
                    Next x
                Next Y
            End If
            ' Set Department
            If Trim(RECSET(0)("DepartmentID")) = "" Or Trim(RECSET(0)("DepartmentID")) = "0" Then
                lstDepartment.Selected(0) = True
            Else
                StringArray = Split(RECSET(0)("DepartmentID"), ",")
                For Y = 1 To lstDepartment.ListCount - 1
                    For x = 0 To UBound(StringArray)
                        If lstDepartment.ItemData(Y) = StringArray(x) Then
                            lstDepartment.Selected(Y) = True
                        End If
                    Next x
                Next Y
            End If
        End If
        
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
        chkUseCruiseDate.Value = IIf(RECSET(0)("UseCruiseDate") = True, 1, 0)
        'cmdDelete.enabled = prvDelete
        cmdSave.enabled = prvModify
    Else
        ' New
        With OriginalData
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
            .Office = ""
            .Department = ""
        End With
        
        Call SelectListItems(lstBrand, "0")
        Call SelectListItems(lstTourMarket, "0")
        Call SelectListItems(lstPackageType, "0")
        Call SelectListItems(lstTourClass, "0")
        Call SelectListItems(lstCustomerType, "0")
        Call SelectListItems(lstCustomerMarket, "0")
        Call SelectListItems(lstOffice, "0")
        Call SelectListItems(lstDepartment, "0")
        Call SelectListItems(lstAgencyChain, "0")
        Call SelectListItems(lstAgencyType, "0")
        Call SelectListItems(lstAgencySubType, "0")
        'cmdDelete.enabled = prvDelete
        cmdSave.enabled = prvModify
        txtMinDays = 0
    End If
    
    Loading = False
    
End Sub

Private Sub lstAgencyChain_LostFocus()

Dim i As Integer

    OriginalData.AgencyChain = ""
    For i = 0 To lstAgencyChain.ListCount - 1
        If lstAgencyChain.Selected(i) = True Then OriginalData.AgencyChain = OriginalData.AgencyChain & lstAgencyChain.ItemData(i) & ","
    Next i
    
End Sub

Private Sub lstAgencySubType_LostFocus()

Dim i As Integer

    OriginalData.AgentSubType = ""
    For i = 0 To lstAgencySubType.ListCount - 1
        If lstAgencySubType.Selected(i) = True Then OriginalData.AgentSubType = OriginalData.AgentSubType & lstAgencySubType.ItemData(i) & ","
    Next i
    
End Sub

Private Sub lstAgencyType_LostFocus()

Dim i As Integer

    OriginalData.AgentType = ""
    For i = 0 To lstAgencyType.ListCount - 1
        If lstAgencyType.Selected(i) = True Then OriginalData.AgentType = OriginalData.AgentType & lstAgencyType.ItemData(i) & ","
    Next i
    
End Sub

Private Sub lstBrand_Click()
    
    'If lstBrand.ListIndex = 0 Then Call ToggleSelectAll(lstBrand)
    Call ToggleSelectAll(lstBrand)
End Sub

Private Sub lstBrand_LostFocus()

Dim i As Integer

    OriginalData.brand = ""
    For i = 0 To lstBrand.ListCount - 1
        If lstBrand.Selected(i) = True Then OriginalData.brand = OriginalData.brand & lstBrand.ItemData(i) & ","
    Next i
    
End Sub

Private Sub lstCustomerMarket_Click()
    
    'If lstCustomerMarket.ListIndex = 0 Then
        Call ToggleSelectAll(lstCustomerMarket)
    'Else
    
    'End If
    
End Sub

Private Sub lstCustomerMarket_LostFocus()

Dim i As Integer

    OriginalData.CustomerMarket = ""
    For i = 0 To lstCustomerMarket.ListCount - 1
        If lstCustomerMarket.Selected(i) = True Then OriginalData.CustomerMarket = OriginalData.CustomerMarket & lstCustomerMarket.ItemData(i) & ","
    Next i
  
End Sub

Private Sub lstCustomerType_LostFocus()

Dim i As Integer

    OriginalData.CustomerType = ""
    For i = 0 To lstCustomerType.ListCount - 1
        If lstCustomerType.Selected(i) = True Then OriginalData.CustomerType = OriginalData.CustomerType & lstCustomerType.ItemData(i) & ","
    Next i
    
End Sub

Private Sub lstDepartment_LostFocus()

Dim i As Integer

    OriginalData.Department = ""
    For i = 0 To lstDepartment.ListCount - 1
        If lstDepartment.Selected(i) = True Then OriginalData.Department = OriginalData.Department & lstDepartment.ItemData(i) & ","
    Next i

End Sub

Private Sub lstOffice_LostFocus()

Dim i As Integer

    OriginalData.Office = ""
    For i = 0 To lstOffice.ListCount - 1
        If lstOffice.Selected(i) = True Then OriginalData.Office = OriginalData.Office & lstOffice.ItemData(i) & ","
    Next i
    
End Sub

Private Sub lstPackageType_Click()
    
    'If lstPackageType.ListIndex = 0 Then Call ToggleSelectAll(lstPackageType)
    Call ToggleSelectAll(lstPackageType)
End Sub

Private Sub lstPackageType_LostFocus()

Dim i As Integer

    OriginalData.PackageType = ""
    For i = 0 To lstPackageType.ListCount - 1
        If lstPackageType.Selected(i) = True Then OriginalData.PackageType = OriginalData.PackageType & lstPackageType.ItemData(i) & ","
    Next i
    
End Sub

Private Sub lstTourClass_Click()
    
    'If lstTourClass.ListIndex = 0 Then Call ToggleSelectAll(lstTourClass)
    Call ToggleSelectAll(lstTourClass)
End Sub

Private Sub lstTourClass_LostFocus()

Dim i As Integer

    OriginalData.TourClass = ""
    For i = 0 To lstTourClass.ListCount - 1
        If lstTourClass.Selected(i) = True Then OriginalData.TourClass = OriginalData.TourClass & lstTourClass.ItemData(i) & ","
    Next i
    
End Sub

Private Sub lstTourMarket_Click()
    
    'If lstTourMarket.ListIndex = 0 Then Call ToggleSelectAll(lstTourMarket)
    Call ToggleSelectAll(lstTourMarket)
End Sub

Private Sub lstCustomerType_Click()
    
    'If lstCustomerType.ListIndex = 0 Then Call ToggleSelectAll(lstCustomerType)
    Call ToggleSelectAll(lstCustomerType)
End Sub

Private Sub lstAgencyChain_Click()
    
    'If lstAgencyChain.ListIndex = 0 Then Call ToggleSelectAll(lstAgencyChain)
    Call ToggleSelectAll(lstAgencyChain)
End Sub

Private Sub lstAgencyType_Click()
    
    'If lstAgencyType.ListIndex = 0 Then Call ToggleSelectAll(lstAgencyType)
    Call ToggleSelectAll(lstAgencyType)
End Sub

Private Sub lstAgencySubType_Click()
    
    'If lstAgencySubType.ListIndex = 0 Then Call ToggleSelectAll(lstAgencySubType)
    Call ToggleSelectAll(lstAgencySubType)
End Sub

Private Sub lstOffice_Click()
    
    'If lstOffice.ListIndex = 0 Then Call ToggleSelectAll(lstOffice)
    Call ToggleSelectAll(lstOffice)
End Sub

Private Sub lstDepartment_Click()

    'If lstDepartment.ListIndex = 0 Then Call ToggleSelectAll(lstDepartment)
    Call ToggleSelectAll(lstDepartment)
End Sub

Private Sub CheckDependencies(lstParent As ListBox)
Dim txtSQL$
Dim strValues As String
Dim lstDependant As ListBox
    
    If Not Loading Then
        Select Case lstParent.Name
        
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
'    If Not Loading Then
'        Select Case lstParent.Name
'        Case "lstCustomerMarket":
'            Set lstDependant = lstCustomerMarket
'            txtSQL$ = "SELECT DISTINCT market_code, CustomerMarket FROM dbo.vw_CustomerGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND market_code <> 0" & _
'                BuildDependencyQuery(lstCustomerType, "customer_code") & _
'                " ORDER BY CustomerMarket"
'
'        Case "lstAgencyChain":
'            'Set lstDependant = lstAgencyChain
'            txtSQL$ = "SELECT DISTINCT agency_chain_code, RetailChain FROM dbo.vw_CustomerGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND agency_chain_code <> 0" & _
'                BuildDependencyQuery(lstCustomerType, "customer_code") & _
'                BuildDependencyQuery(lstCustomerMarket, "market_code") & _
'                " ORDER BY RetailChain"
'
'        Case "lstAgencyType":
'            'Set lstDependant = lstAgencyType
'            txtSQL$ = "SELECT DISTINCT agency_code, AgencyType FROM dbo.vw_CustomerGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND agency_code <> 0" & _
'                BuildDependencyQuery(lstCustomerType, "customer_code") & _
'                BuildDependencyQuery(lstCustomerMarket, "market_code") & _
'                BuildDependencyQuery(lstAgencyChain, "agency_chain_code") & _
'                " ORDER BY AgencyType"
'
'        Case "lstAgencySubType":
'            'Set lstDependant = lstAgencySubType
'            txtSQL$ = "SELECT DISTINCT agency_subtype_code, AgencySubType FROM dbo.vw_CustomerGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND agency_subtype_code <> 0" & _
'                BuildDependencyQuery(lstCustomerType, "customer_code") & _
'                BuildDependencyQuery(lstCustomerMarket, "market_code") & _
'                BuildDependencyQuery(lstAgencyChain, "agency_chain_code") & _
'                BuildDependencyQuery(lstAgencyType, "agency_code") & _
'                " ORDER BY AgencySubType"
'
''
''     txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'AGENT SUB TYPE' AND id > 0 ORDER BY description"
''    Call LoadBox_wText(lstAgencySubType, txtSQL$, 0, vALL)
'
'
'
'
'        Case "lstTourMarket":
'            'Set lstDependant = lstTourMarket
'            txtSQL$ = "SELECT DISTINCT tour_market_id, TourMarket FROM dbo.vw_ProductGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND tour_market_id <> 0" & _
'                BuildDependencyQuery(lstBrand, "brand_id") & _
'                " ORDER BY TourMarket"
'
'        Case "lstPackageType":
'            'Set lstDependant = lstPackageType
'            txtSQL$ = "SELECT DISTINCT pckg_type, PackageType FROM dbo.vw_ProductGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND pckg_type <> 0" & _
'                BuildDependencyQuery(lstBrand, "brand_id") & _
'                BuildDependencyQuery(lstTourMarket, "tour_market_id") & _
'                " ORDER BY PackageType"
'
'        Case "lstTourClass":
'            'Set lstDependant = lstTourClass
'            txtSQL$ = "SELECT DISTINCT tour_classification_id, TourClass FROM dbo.vw_ProductGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND tour_classification_id <> 0" & _
'                BuildDependencyQuery(lstBrand, "brand_id") & _
'                BuildDependencyQuery(lstTourMarket, "tour_market_id") & _
'                BuildDependencyQuery(lstPackageType, "pckg_type") & _
'                " ORDER BY TourClass"
'
'        Case "lstDepartment":
'            'Set lstDependant = lstDepartment
'            txtSQL$ = "SELECT department_id, office_name + ' - ' + department FROM dbo.department JOIN dbo.office ON department.office_id = office.office_id " & _
'                BuildDependencyQuery(lstOffice, "department.Office_id") & _
'                txtSQL$ & " ORDER BY office_name, department"
'
'        End Select
'
'        'If Not lstDependant Is Nothing Then
'            'Call LoadBox_wText(lstDependant, txtSQL$, 0, vALL)
'            Call LoadBox_wText(lstParent, txtSQL$, 0, vALL)
'
'            'lstDependant.Selected(0) = True
'            'lstDependant.Refresh
'            lstParent.Refresh
'            'Call CheckDependencies(lstDependant)
'        'End If
'    End If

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
                    If lstValues.ItemData(i) = Val(aryItems(j)) Then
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

Private Sub lstTourMarket_LostFocus()

Dim i As Integer

    OriginalData.TourMarket = ""
    For i = 0 To lstTourMarket.ListCount - 1
        If lstTourMarket.Selected(i) = True Then OriginalData.TourMarket = OriginalData.TourMarket & lstTourMarket.ItemData(i) & ","
    Next i
    
End Sub

Private Sub tabInvoice_BeforeClick(Cancel As Integer)

    gPreviousIndex = tabInvoice.SelectedItem.Index
    
End Sub

Private Sub tabInvoice_Click()

    If (tabInvoice.SelectedItem.Index > 7 And tabInvoice.SelectedItem.Index < 11) And (grdPackage.Rows > (grdPackage.FixedRows + 1)) Then
        Call MsgBox("Package filtering is not applicable when a specific Package has been selected.", vbOKOnly, GetAppTitle)
        tabInvoice.SelectedItem = tabInvoice.tabs(gPreviousIndex)
        Exit Sub
    End If
    
    If (tabInvoice.SelectedItem.Index > 1 And tabInvoice.SelectedItem.Index < 7) And (grdCustomer.Rows > (grdCustomer.FixedRows + 1)) Then
        Call MsgBox("Customer filtering is not applicable when a specific Customer has been selected.", vbOKOnly, GetAppTitle)
        tabInvoice.SelectedItem = tabInvoice.tabs(gPreviousIndex)
        Exit Sub
    End If
    
    Select Case tabInvoice.SelectedItem.Index
        Case 1:
            fraCustomer.ZOrder 0
        Case 2:
            fraCustomerTypes.ZOrder 0
            'Call SelectListItems(lstCustomerType, OriginalData.CustomerType)
            'Call CheckDependencies(lstCustomerType)
        Case 3:
            fraCustomerMarkets.ZOrder 0
            'Call CheckDependencies(lstCustomerMarket)
            'Call SelectListItems(lstCustomerMarket, OriginalData.CustomerMarket)
            
        Case 4:
            fraAgencyChain.ZOrder 0
            'Call CheckDependencies(lstAgencyChain)
            'Call SelectListItems(lstAgencyChain, OriginalData.AgencyChain)
        Case 5:
            fraAgencyType.ZOrder 0
            'Call CheckDependencies(lstAgencyType)
            'If Trim(OriginalData.AgentType) <> "" Then Call SelectListItems(lstAgencyType, OriginalData.AgentType)
        Case 6:
            fraAgencySubType.ZOrder 0
            'Call CheckDependencies(lstAgencySubType)
            'Call SelectListItems(lstAgencySubType, OriginalData.AgentSubType)
        Case 7:
            fraPackage.ZOrder 0
        Case 8:
            fraBrand.ZOrder 0
            'Call SelectListItems(lstBrand, OriginalData.brand)
            'Call CheckDependencies(lstBrand)
        Case 9:
            fraTourMarket.ZOrder 0
            'Call SelectListItems(lstTourMarket, OriginalData.TourMarket)
            'Call CheckDependencies(lstTourMarket)
        Case 10:
            fraPackageType.ZOrder 0
            'Call SelectListItems(lstPackageType, OriginalData.PackageType)
            'Call CheckDependencies(lstPackageType)
        Case 11:
            fraTourClass.ZOrder 0
            'Call CheckDependencies(lstTourClass)
            'Call SelectListItems(lstTourClass, OriginalData.TourClass)
        Case 12:
            fraOffice.ZOrder 0
            'Call SelectListItems(lstOffice, OriginalData.Office)
            'Call CheckDependencies(lstDepartment)
        Case 13:
            fraDepartment.ZOrder 0
            'Call SelectListItems(lstDepartment, OriginalData.Department)
            'Call CheckDependencies(lstDepartment)
    End Select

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
        'pgh - Remove in reverse so we don't muck up the row numbers
        For i = Max(grdPackage.row, grdPackage.rowsel) To Min(grdPackage.row, grdPackage.rowsel) Step -1
            grdPackage.row = i
            If grdPackage.row > grdPackage.FixedRows Then
                grdPackage.RemoveItem (grdPackage.row)
            End If
        Next i
    End Select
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
        'pgh - Remove in reverse so we don't muck up the row numbers
        For i = Max(grdCustomer.row, grdCustomer.rowsel) To Min(grdCustomer.row, grdCustomer.rowsel) Step -1
            grdCustomer.row = i
            If grdCustomer.row > grdCustomer.FixedRows Then
                grdCustomer.RemoveItem (grdCustomer.row)
            End If
        Next i
    End Select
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
