VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmCostRes 
   Caption         =   "Cost Breakdown by Reservation Report"
   ClientHeight    =   8145
   ClientLeft      =   555
   ClientTop       =   840
   ClientWidth     =   11790
   LinkTopic       =   "Form1"
   ScaleHeight     =   8145
   ScaleWidth      =   11790
   Begin VB.Frame fme2 
      BorderStyle     =   0  'None
      Height          =   2775
      Index           =   1
      Left            =   240
      TabIndex        =   31
      Top             =   2880
      Width           =   5175
      Begin VB.ListBox lstOffice 
         Height          =   2535
         Left            =   240
         Style           =   1  'Checkbox
         TabIndex        =   32
         Top             =   120
         Width           =   4815
      End
   End
   Begin VB.Frame fme2 
      BorderStyle     =   0  'None
      Height          =   2775
      Index           =   2
      Left            =   240
      TabIndex        =   33
      Top             =   2880
      Width           =   5175
      Begin VB.ListBox lstContractType 
         Height          =   2535
         Left            =   240
         Style           =   1  'Checkbox
         TabIndex        =   34
         Top             =   120
         Width           =   4815
      End
   End
   Begin VB.Frame fmeRes 
      Height          =   1815
      Left            =   8040
      TabIndex        =   44
      Top             =   480
      Width           =   2535
      Begin VB.TextBox txtTripId 
         Height          =   285
         Index           =   0
         Left            =   720
         TabIndex        =   9
         Top             =   600
         Width           =   1335
      End
      Begin VB.TextBox txtTripId 
         Height          =   285
         Index           =   1
         Left            =   720
         TabIndex        =   10
         Top             =   1080
         Width           =   1335
      End
      Begin VB.CheckBox chkSearch 
         Caption         =   "Search by Reservation#"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   8
         Top             =   240
         Width           =   2175
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "F&rom:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   46
         Top             =   600
         Width           =   495
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "&To:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   45
         Top             =   1080
         Width           =   375
      End
   End
   Begin VB.Frame fmeDateRange 
      Height          =   1815
      Left            =   5040
      TabIndex        =   41
      Top             =   480
      Width           =   2655
      Begin VB.CheckBox chkSearch 
         Caption         =   "Search by Departure Date"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   5
         Top             =   240
         Width           =   2295
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   300
         Index           =   0
         Left            =   720
         TabIndex        =   6
         Top             =   600
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   529
         _Version        =   393216
         Format          =   164167681
         CurrentDate     =   36804
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   300
         Index           =   1
         Left            =   720
         TabIndex        =   7
         Top             =   1080
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   529
         _Version        =   393216
         Format          =   164167681
         CurrentDate     =   36804
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "&To:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   43
         Top             =   1080
         Width           =   255
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "F&rom:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   3
         Left            =   0
         TabIndex        =   42
         Top             =   600
         Width           =   495
      End
   End
   Begin VB.Frame fmeTour 
      Height          =   1815
      Left            =   240
      TabIndex        =   37
      Top             =   480
      Width           =   4455
      Begin VB.CheckBox chkSearch 
         Caption         =   "Search by Tour Information"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   1
         Top             =   240
         Width           =   2295
      End
      Begin VB.ComboBox cmbGroupFrom 
         Height          =   315
         Left            =   2040
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   960
         Width           =   2295
      End
      Begin VB.ComboBox cmbGroupTo 
         Height          =   315
         Left            =   2040
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   1320
         Width           =   2295
      End
      Begin VB.ComboBox cmbTour 
         Height          =   315
         Left            =   2040
         TabIndex        =   2
         Top             =   600
         Width           =   2295
      End
      Begin VB.Label lbl 
         Caption         =   "Departure Date (From) :"
         Height          =   255
         Index           =   9
         Left            =   120
         TabIndex        =   40
         Top             =   990
         Width           =   1815
      End
      Begin VB.Label lbl 
         Caption         =   "Departure Date (To) :"
         Height          =   255
         Index           =   10
         Left            =   120
         TabIndex        =   39
         Top             =   1350
         Width           =   1575
      End
      Begin VB.Label lbl 
         Caption         =   "Precursor Tour :"
         Height          =   255
         Index           =   8
         Left            =   120
         TabIndex        =   38
         Top             =   630
         Width           =   1215
      End
   End
   Begin VB.CheckBox chkOtherServices 
      Caption         =   "Show Other Services Section"
      Height          =   255
      Left            =   8040
      TabIndex        =   18
      Top             =   7080
      Width           =   2415
   End
   Begin VB.Frame frmSupplier 
      Caption         =   "Suppliers"
      Height          =   1575
      Left            =   120
      TabIndex        =   30
      Top             =   6000
      Width           =   7335
      Begin VB.ListBox lstSupp 
         Height          =   1230
         Left            =   120
         TabIndex        =   13
         Top             =   240
         Width           =   6015
      End
      Begin VB.CommandButton btnopt 
         Caption         =   "&Add"
         Height          =   255
         Index           =   0
         Left            =   6240
         TabIndex        =   14
         Top             =   480
         Width           =   975
      End
      Begin VB.CommandButton btnopt 
         Caption         =   "Re&move"
         Height          =   255
         Index           =   1
         Left            =   6240
         TabIndex        =   15
         Top             =   1080
         Width           =   975
      End
   End
   Begin VB.CheckBox chkZeroCosts 
      Caption         =   "Include zero estimated costs"
      Height          =   255
      Left            =   8040
      TabIndex        =   17
      Top             =   6600
      Width           =   2415
   End
   Begin VB.CheckBox chkRptType 
      Caption         =   "Only show unpaid costs"
      Height          =   255
      Left            =   8040
      TabIndex        =   16
      Top             =   6120
      Width           =   2175
   End
   Begin VB.CommandButton cmd 
      Caption         =   "Exit"
      Height          =   375
      Index           =   1
      Left            =   7200
      TabIndex        =   20
      Top             =   7680
      Width           =   1215
   End
   Begin VB.CommandButton cmd 
      Caption         =   "View Report"
      Height          =   375
      Index           =   0
      Left            =   3600
      TabIndex        =   19
      Top             =   7680
      Width           =   1215
   End
   Begin VB.ComboBox cmbCompany 
      Height          =   315
      Left            =   2880
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   120
      Width           =   4815
   End
   Begin VB.Frame fme2 
      BorderStyle     =   0  'None
      Height          =   2775
      Index           =   3
      Left            =   240
      TabIndex        =   35
      Top             =   2880
      Width           =   5175
      Begin VB.ListBox lstCurrency 
         Height          =   2535
         Left            =   240
         Style           =   1  'Checkbox
         TabIndex        =   36
         Top             =   120
         Width           =   4815
      End
   End
   Begin VB.Frame fme 
      BorderStyle     =   0  'None
      Height          =   2775
      Index           =   1
      Left            =   6000
      TabIndex        =   29
      Top             =   3000
      Width           =   5415
      Begin VB.ListBox lstBrand 
         Height          =   2535
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   21
         Top             =   120
         Width           =   5175
      End
   End
   Begin VB.Frame fme 
      BorderStyle     =   0  'None
      Height          =   2775
      Index           =   4
      Left            =   6000
      TabIndex        =   28
      Top             =   3000
      Width           =   5415
      Begin VB.ListBox lstTourClassification 
         Height          =   2535
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   24
         Top             =   120
         Width           =   5175
      End
   End
   Begin VB.Frame fme 
      BorderStyle     =   0  'None
      Height          =   2775
      Index           =   3
      Left            =   6000
      TabIndex        =   27
      Top             =   3000
      Width           =   5415
      Begin VB.ListBox lstTourMarket 
         Height          =   2535
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   23
         Top             =   120
         Width           =   5175
      End
   End
   Begin VB.Frame fme 
      BorderStyle     =   0  'None
      Height          =   2775
      Index           =   2
      Left            =   6000
      TabIndex        =   26
      Top             =   3000
      Width           =   5415
      Begin VB.ListBox lstPackageType 
         Height          =   2535
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   22
         Top             =   120
         Width           =   5175
      End
   End
   Begin MSComctlLib.TabStrip TabStrip1 
      Height          =   3255
      Left            =   5880
      TabIndex        =   12
      Top             =   2640
      Width           =   5775
      _ExtentX        =   10186
      _ExtentY        =   5741
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   4
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Brand"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Product Type"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Tour Market"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab4 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Tour Classification"
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.TabStrip TabStrip2 
      Height          =   3495
      Left            =   120
      TabIndex        =   11
      Top             =   2400
      Width           =   5535
      _ExtentX        =   9763
      _ExtentY        =   6165
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   3
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Booking Office"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Contract Type"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Cost Currency"
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Company:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   2040
      TabIndex        =   25
      Top             =   150
      Width           =   735
   End
End
Attribute VB_Name = "frmCostRes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Define form level variables
Option Explicit
Dim Loading As Integer
Dim txtSQL As String
Dim activate_flag As Boolean
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub btnopt_Click(Index As Integer)
    If Index = 0 Then
        load frmFindRef
        gCHANGE = False
        frmFindRef.optRef(1).Value = True
        frmFindRef.optRef(0).enabled = False
        frmFindRef.Show vbModal
        If gCHANGE = True Then
            If Val(frmFindRef.Tag) > 0 Then
                lstSupp.AddItem Trim(frmFindRef.txtItem(0).Text)
                lstSupp.ItemData(lstSupp.NewIndex) = Val(frmFindRef.Tag)
            End If
            Unload frmFindRef
            Set frmFindRef = Nothing
        End If
    Else
        If lstSupp.ListIndex < 0 Then Exit Sub
        If lstSupp.ListCount = 1 Then
            lstSupp.clear
        Else
            lstSupp.RemoveItem (lstSupp.ListIndex)
            lstSupp.ListIndex = 0
        End If
    End If
End Sub

Private Sub chkSearch_Click(Index As Integer)

    Select Case Index
        Case 0:
            If chkSearch(0).Value = vbChecked Then
                txtTripId(0).enabled = True
                txtTripId(1).enabled = True
            Else
                txtTripId(0).enabled = False
                txtTripId(1).enabled = False
            End If
        Case 1:
            If chkSearch(1).Value = vbChecked Then
                dtPick(0).enabled = True
                dtPick(1).enabled = True
                chkSearch(2).Value = vbUnchecked
            Else
                dtPick(0).enabled = False
                dtPick(1).enabled = False
            End If
        Case 2:
            If chkSearch(2).Value = vbChecked Then
                cmbTour.enabled = True
                cmbGroupFrom.enabled = True
                cmbGroupTo.enabled = True
                chkSearch(1).Value = vbUnchecked
            Else
                cmbTour.enabled = False
                cmbGroupFrom.enabled = False
                cmbGroupTo.enabled = False
            End If
    End Select
End Sub

Private Sub cmbCompany_Click()
    If Loading Then Exit Sub
    
    'ReLoad office list box
    txtSQL = "SELECT office_id, office_name FROM office WHERE office.company_code = " & cmbCompany.ItemData(cmbCompany.ListIndex) & " ORDER BY office_name"
    Call LoadBox_wText(lstOffice, txtSQL, 0, vALL)
End Sub

Private Sub cmbGroupFrom_LostFocus()
    If cmbGroupFrom.ListCount > 0 And cmbGroupTo.ListCount > 0 Then
        If cmbGroupTo.ItemData(cmbGroupTo.ListIndex) < cmbGroupFrom.ItemData(cmbGroupFrom.ListIndex) Then
            cmbGroupTo.ListIndex = cmbGroupFrom.ListIndex
        End If
    End If
End Sub

Private Sub cmbGroupTo_LostFocus()
    If cmbGroupFrom.ListCount > 0 And cmbGroupTo.ListCount > 0 Then
        If cmbGroupTo.ItemData(cmbGroupTo.ListIndex) < cmbGroupFrom.ItemData(cmbGroupFrom.ListIndex) Then
            cmbGroupTo.ListIndex = cmbGroupFrom.ListIndex
        End If
    End If
End Sub

Private Sub cmbTour_Click()
    txtSQL = "SELECT DISTINCT group_id, CONVERT(varchar(5),group_id) + ' - ' + group_desc"
    txtSQL = txtSQL$ & " FROM tour WHERE tour_id = " & cmbTour.ItemData(cmbTour.ListIndex) & " AND group_id > 0 ORDER BY group_id"
    Call LoadBox(cmbGroupTo, txtSQL, 0)
    Call LoadBox(cmbGroupFrom, txtSQL, 0)
End Sub

Private Sub cmbTour_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call cmbTour_LostFocus
    End If
End Sub

Private Sub cmbTour_LostFocus()
    If cmbTour.ListIndex < 0 Then
        If Len(Trim(cmbTour.Text)) > 0 Then
            If IsNumeric(cmbTour.Text) Then
                txtSQL$ = "SELECT DISTINCT tour_id, CONVERT(varchar(5), tour_id) + ' - ' + description FROM tour WHERE tour_id = " & cmbTour.Text
            Else
                txtSQL$ = "SELECT DISTINCT tour_id, CONVERT(varchar(5), tour_id) + ' - ' + description FROM tour WHERE description LIKE '" & FixQuote(cmbTour.Text) & "%'"
            End If
            Call LoadBox(cmbTour, txtSQL$, 0)
        End If
    End If
End Sub

Private Sub cmd_Click(Index As Integer)
Dim i As Integer
Dim frmTxt As String
Dim frmGrpTxt As String
Dim sort() As String
Dim param() As String
Dim subfrmTxt() As String
Dim rptTitle As String
Dim rptName As String
Dim companies As String
Dim offices As String
Dim contractTypes As String
Dim currencytypes As String
Dim Suppliers As String
Dim brands As String
Dim packageTypes As String
Dim tourMarkets As String
Dim tourClassifications As String
Dim stDate As String
Dim endDate As String
Dim rpt_criteria As String

    If Index = 0 Then
        
        If frmCostRes.Tag = "3" Then    'Schedule of Paid/Unpaid Services
            If chkSearch(1).Value = vbUnchecked And chkSearch(2).Value = vbUnchecked Then
                MsgBox "Select a Precursor Tour or Departure Date range", vbExclamation, GetAppTitle
                Exit Sub
            End If
        End If

        'Validate search criteria - Tour Information
        If chkSearch(2).Value = vbChecked Then
            If cmbTour.ListCount <= 0 Then
                MsgBox "Select a precursor tour", vbExclamation, GetAppTitle
                Exit Sub
            End If
            If cmbGroupFrom.ListCount <= 0 Then
                MsgBox "Select a From departure date", vbExclamation, GetAppTitle
                Exit Sub
            End If
            If cmbGroupTo.ListCount <= 0 Then
                MsgBox "Select a To departure date", vbExclamation, GetAppTitle
                Exit Sub
            End If
            If cmbGroupTo.ItemData(cmbGroupTo.ListIndex) < cmbGroupFrom.ItemData(cmbGroupFrom.ListIndex) Then
                MsgBox "To departure date must be greater than or equal to From departure date", vbOKOnly, GetAppTitle
                Exit Sub
            End If
        End If
        
        'Validate search criteria - Service/Departure Date
        If chkSearch(1).Value = vbChecked Then
            If CDate(dtPick(0).Value) > CDate(dtPick(1).Value) Then
                MsgBox "Please check the dates", vbOKOnly, GetAppTitle
                Exit Sub
            End If
        End If

        'Validate search criteria - reservation numbers
        If chkSearch(0).Value = vbChecked Then
            If (Val(txtTripId(0).Text) <= 0 Or Val(txtTripId(1).Text) <= 0) Or (Val(txtTripId(1).Text) < Val(txtTripId(0).Text)) Then
                MsgBox "Invalid Reservation#", vbOKOnly, GetAppTitle
                Exit Sub
            End If
        End If

        If lstOffice.ListCount > 0 Then
            If lstOffice.selCount <= 0 Then
                Call MsgBox("Select an office(s).", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        End If

        If lstContractType.ListCount > 0 Then
            If lstContractType.selCount <= 0 Then
                Call MsgBox("Select a contract type(s).", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        End If

        If lstCurrency.ListCount > 0 Then
            If lstCurrency.selCount <= 0 Then
                Call MsgBox("Select a currency(s).", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        End If

        If lstBrand.ListCount > 0 Then
            If lstBrand.selCount <= 0 Then
                Call MsgBox("Select a brand(s).", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        End If
        If lstPackageType.ListCount > 0 Then
            If lstPackageType.selCount <= 0 Then
                Call MsgBox("Select a product type(s).", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        End If
        If lstTourMarket.ListCount > 0 Then
            If lstTourMarket.selCount <= 0 Then
                Call MsgBox("Select a tour market(s).", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        End If
        If lstTourClassification.ListCount > 0 Then
            If lstTourClassification.selCount <= 0 Then
                Call MsgBox("Select a tour class(s).", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        End If
        
        If frmCostRes.Tag = "3" Then
            
            rpt_criteria = ""
            
            'Set Parameter List
            ReDim param(23)
            param(1) = ""
            param(2) = ""
            param(3) = ""
            param(4) = ""
            If chkSearch(2).Value = vbChecked Then
                param(5) = CStr(cmbTour.ItemData(cmbTour.ListIndex))
                param(6) = CStr(cmbGroupFrom.ItemData(cmbGroupFrom.ListIndex))
                param(7) = CStr(cmbGroupTo.ItemData(cmbGroupTo.ListIndex))
                rpt_criteria = "Tour = " & Trim(cmbTour.List(cmbTour.ListIndex)) & "^"
                rpt_criteria = rpt_criteria & "Tour Dept From = " & Trim(cmbGroupFrom.List(cmbGroupFrom.ListIndex)) & "^"
                rpt_criteria = rpt_criteria & "Tour Dept To = " & Trim(cmbGroupTo.List(cmbGroupTo.ListIndex)) & "^"
            Else
                param(5) = "0"
                param(6) = "0"
                param(7) = "0"
            End If
            If chkSearch(1).Value = vbChecked Then
                param(8) = CStr(Format(dtPick(0).Value, gDateFmt))
                param(9) = CStr(Format(dtPick(1).Value, gDateFmt))
                rpt_criteria = rpt_criteria & "Dept From = " & Trim(param(4)) & "^"
                rpt_criteria = rpt_criteria & "Dept To = " & Trim(param(5)) & "^"
            Else
                param(8) = "01 Jan 1900"
                param(9) = "01 Jan 1900"
            End If
            
            param(10) = cmbCompany.ItemData(cmbCompany.ListIndex)
            rpt_criteria = rpt_criteria & "Company = " & cmbCompany.List(cmbCompany.ListIndex) & "^"
            
            'Determine office selection criteria
            param(11) = ""
            If lstOffice.Selected(0) = False Then
                rpt_criteria = rpt_criteria & "Offices = "
                For i = 1 To lstOffice.ListCount - 1
                    If lstOffice.Selected(i) = True Then
                        If Len(param(11)) = 0 Then
                            param(11) = lstOffice.ItemData(i)
                        Else
                            param(11) = param(11) & ", " & lstOffice.ItemData(i)
                        End If
                        rpt_criteria = rpt_criteria & lstOffice.List(i) & ", "
                    End If
                Next i
                rpt_criteria = rpt_criteria & "^"
            End If
            
            'Determine contract type selection criteria
            param(12) = ""
            If lstContractType.Selected(0) = False Then
                rpt_criteria = rpt_criteria & "Contract Types = "
                For i = 1 To lstContractType.ListCount - 1
                    If lstContractType.Selected(i) = True Then
                        If Len(param(12)) = 0 Then
                            param(12) = lstContractType.ItemData(i)
                        Else
                            param(12) = param(12) & ", " & lstContractType.ItemData(i)
                        End If
                        rpt_criteria = rpt_criteria & lstContractType.List(i) & ", "
                    End If
                Next i
                rpt_criteria = rpt_criteria & "^"
            End If
            
            'Determine supplier(s) selection criteria
            param(13) = ""
            If lstSupp.ListCount > 0 Then
                rpt_criteria = rpt_criteria & "Suppliers = "
                For i = 0 To lstSupp.ListCount - 1
                    If Len(param(13)) = 0 Then
                        param(13) = lstSupp.ItemData(i)
                    Else
                        param(13) = param(13) & ", " & lstSupp.ItemData(i)
                    End If
                    rpt_criteria = rpt_criteria & lstSupp.List(i) & ", "
                Next i
                rpt_criteria = rpt_criteria & "^"
            End If

            'Determine currency(s) selection criteria
            param(14) = ""
            If lstCurrency.Selected(0) = False Then
                rpt_criteria = rpt_criteria & "Currencies = "
                For i = 1 To lstCurrency.ListCount - 1
                    If lstCurrency.Selected(i) = True Then
                        If Len(param(14)) = 0 Then
                            param(14) = Trim(Left(lstCurrency.List(i), InStr(lstCurrency.List(i), "-") - 1))
                        Else
                            param(14) = param(14) & ", " & Trim(Left(lstCurrency.List(i), InStr(lstCurrency.List(i), "-") - 1))
                        End If
                        rpt_criteria = rpt_criteria & Trim(Left(lstCurrency.List(i), InStr(lstCurrency.List(i), "-") - 1)) & ", "
                    End If
                Next i
                rpt_criteria = rpt_criteria & "^"
            End If
            
            'Determine brand selection criteria
            param(15) = ""
            If lstBrand.Selected(0) = False Then
                rpt_criteria = rpt_criteria & "Brands = "
                For i = 1 To lstBrand.ListCount - 1
                    If lstBrand.Selected(i) = True Then
                        If Len(param(15)) = 0 Then
                            param(15) = lstBrand.ItemData(i)
                        Else
                            param(15) = param(15) & ", " & lstBrand.ItemData(i)
                        End If
                        rpt_criteria = rpt_criteria & lstBrand.List(i) & ", "
                    End If
                Next i
                rpt_criteria = rpt_criteria & "^"
            End If

            'Determine package type selection criteria
            param(16) = ""
            If lstPackageType.Selected(0) = False Then
                rpt_criteria = rpt_criteria & "Package Types = "
                For i = 1 To lstPackageType.ListCount - 1
                    If lstPackageType.Selected(i) = True Then
                        If Len(param(16)) = 0 Then
                            param(16) = lstPackageType.ItemData(i)
                        Else
                            param(16) = param(16) & ", " & lstPackageType.ItemData(i)
                        End If
                        rpt_criteria = rpt_criteria & lstPackageType.List(i) & ", "
                    End If
                Next i
                rpt_criteria = rpt_criteria & "^"
            End If

            'Determine tour market selection criteria
            param(17) = ""
            If lstTourMarket.Selected(0) = False Then
                rpt_criteria = rpt_criteria & "Tour Markets = "
                For i = 1 To lstTourMarket.ListCount - 1
                    If lstTourMarket.Selected(i) = True Then
                        If Len(param(17)) = 0 Then
                            param(17) = lstTourMarket.ItemData(i)
                        Else
                            param(17) = param(17) & ", " & lstTourMarket.ItemData(i)
                        End If
                        rpt_criteria = rpt_criteria & lstTourMarket.List(i) & ", "
                    End If
                Next i
                rpt_criteria = rpt_criteria & "^"
            End If

            'Determine tour classification selection criteria
            param(18) = ""
            If lstTourClassification.Selected(0) = False Then
                rpt_criteria = rpt_criteria & "Tour Classifications = "
                For i = 1 To lstTourClassification.ListCount - 1
                    If lstTourClassification.Selected(i) = True Then
                        If Len(param(18)) = 0 Then
                            param(18) = lstTourClassification.ItemData(i)
                        Else
                            param(18) = param(18) & ", " & lstTourClassification.ItemData(i)
                        End If
                        rpt_criteria = rpt_criteria & lstTourClassification.List(i) & ", "
                    End If
                Next i
                rpt_criteria = rpt_criteria & "^"
            End If

            'Include search criteria - reservation numbers
            If chkSearch(0).Value = 1 Then
                param(19) = Val(txtTripId(0).Text)
                param(20) = Val(txtTripId(1).Text)
                rpt_criteria = rpt_criteria & "Res# From = " & Val(txtTripId(0).Text) & "^"
                rpt_criteria = rpt_criteria & "Res# To = " & Val(txtTripId(1).Text) & "^"
            Else
                param(19) = "0"
                param(20) = "0"
            End If

            'Include only unpaid costs
            If chkRptType.Value = vbChecked Then
                param(21) = 1
                rpt_criteria = rpt_criteria & "Include Unpaid Costs = Yes^"
            Else
                param(21) = 0
            End If

            'Include zero estimated costs
            If chkZeroCosts.Value = vbChecked Then
                param(22) = 1
                rpt_criteria = rpt_criteria & "Include Zero Estimated Costs = Yes^"
            Else
                param(22) = 0
            End If

            'Include Other Services Section
            If chkOtherServices.Value = vbChecked Then
                param(23) = 1
            Else
                param(23) = 0
            End If

            param(1) = Left(rpt_criteria, 254)
            param(2) = mId(rpt_criteria, 255, 254)
            param(3) = mId(rpt_criteria, 509, 254)
            param(4) = mId(rpt_criteria, 763, 254)

            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
            frmTxt = ""
            rptTitle = "Schedule of Paid/Unpaid Services"
            rptName = gRPTDIR & "UnpaidServSched.rpt"

        ElseIf frmCostRes.Tag = "1" Or frmCostRes.Tag = "2" Then

            If chkSearch(0).Value = vbUnchecked And chkSearch(1).Value = vbUnchecked Then
                MsgBox "Select a Date Range or Res# Range", vbExclamation, GetAppTitle
                Exit Sub
            End If
            
            frmTxt$ = "{trip_header_view.company_code} = " & cmbCompany.ItemData(cmbCompany.ListIndex)

            'Determine office selection criteria
            offices = ""
            If lstOffice.Selected(0) = False Then
                For i = 1 To lstOffice.ListCount - 1
                    If lstOffice.Selected(i) = True Then
                        If Len(offices) = 0 Then
                            offices = lstOffice.ItemData(i)
                        Else
                            offices = offices & ", " & lstOffice.ItemData(i)
                        End If
                    End If
                Next i
            End If

            If Trim(offices) <> "" Then
                frmTxt$ = frmTxt$ & " AND {trip_header_view.office_id} IN [" & offices & "]"
            End If

            'Determine contract type selection criteria
            contractTypes = ""
            If lstContractType.Selected(0) = False Then
                For i = 1 To lstContractType.ListCount - 1
                    If lstContractType.Selected(i) = True Then
                        If Len(contractTypes) = 0 Then
                            contractTypes = lstContractType.ItemData(i)
                        Else
                            contractTypes = contractTypes & ", " & lstContractType.ItemData(i)
                        End If
                    End If
                Next i
            End If

            If Trim(contractTypes) <> "" Then
                If frmCostRes.Tag = "1" Then
                    frmTxt$ = frmTxt$ & " AND {fit_trip_detail_view1.supplier_type} IN [" & contractTypes & "]"
                ElseIf frmCostRes.Tag = "2" Then
                    frmTxt$ = frmTxt$ & " AND {fit_trip_detail_supplier.supplier_type} IN [" & contractTypes & "]"
                End If
            End If

            'Determine currency selection criteria
            currencytypes = ""
            If lstCurrency.Selected(0) = False Then
                For i = 1 To lstCurrency.ListCount - 1
                    If lstCurrency.Selected(i) = True Then
                        If Len(currencytypes) = 0 Then
                            currencytypes = "'" & Trim(Left(lstCurrency.List(i), InStr(lstCurrency.List(i), "-") - 1)) & "'"
                        Else
                            currencytypes = currencytypes & ", '" & Trim(Left(lstCurrency.List(i), InStr(lstCurrency.List(i), "-") - 1)) & "'"
                        End If
                    End If
                Next i
            End If

            If Trim(currencytypes) <> "" Then
                If frmCostRes.Tag = "1" Then
                    frmTxt$ = frmTxt$ & " AND {fit_trip_detail_view1.currency_code} IN [" & currencytypes & "]"
                ElseIf frmCostRes.Tag = "2" Then
                    frmTxt$ = frmTxt$ & " AND {fit_trip_detail_supplier.currency_code} IN [" & currencytypes & "]"
                End If
            End If

            'Determine supplier(s) selection criteria
            Suppliers = ""
            For i = 0 To lstSupp.ListCount - 1
                If Len(Suppliers) = 0 Then
                    Suppliers = lstSupp.ItemData(i)
                Else
                    Suppliers = Suppliers & ", " & lstSupp.ItemData(i)
                End If
            Next i
            
            If Trim(Suppliers) <> "" Then
                If frmCostRes.Tag = "1" Then
                    frmTxt$ = frmTxt$ & " AND {fit_trip_detail_view1.supplier_id} IN [" & Suppliers & "]"
                ElseIf frmCostRes.Tag = "2" Then
                    frmTxt$ = frmTxt$ & " AND {fit_trip_detail_supplier.supplier_id} IN [" & Suppliers & "]"
                End If
            End If

            'Determine brand selection criteria
            brands = ""
            If lstBrand.Selected(0) = False Then
                For i = 1 To lstBrand.ListCount - 1
                    If lstBrand.Selected(i) = True Then
                        If Len(brands) = 0 Then
                            brands = lstBrand.ItemData(i)
                        Else
                            brands = brands & ", " & lstBrand.ItemData(i)
                        End If
                    End If
                Next i
            End If

            If Trim(brands) <> "" Then
                If frmCostRes.Tag = "1" Then
                    frmTxt$ = frmTxt$ & " AND {fit_trip_detail_view1.brand_id} IN [" & brands & "]"
                ElseIf frmCostRes.Tag = "2" Then
                    frmTxt$ = frmTxt$ & " AND {fit_trip_detail_supplier.brand_id} IN [" & brands & "]"
                End If
            End If

            'Determine package type selection criteria
            packageTypes = ""
            If lstPackageType.Selected(0) = False Then
                For i = 1 To lstPackageType.ListCount - 1
                    If lstPackageType.Selected(i) = True Then
                        If Len(packageTypes) = 0 Then
                            packageTypes = lstPackageType.ItemData(i)
                        Else
                            packageTypes = packageTypes & ", " & lstPackageType.ItemData(i)
                        End If
                    End If
                Next i
            End If

            If Trim(packageTypes) <> "" Then
                If frmCostRes.Tag = "1" Then
                    frmTxt$ = frmTxt$ & " AND {fit_trip_detail_view1.pckg_type} IN [" & packageTypes & "]"
                ElseIf frmCostRes.Tag = "2" Then
                    frmTxt$ = frmTxt$ & " AND {fit_trip_detail_supplier.pckg_type} IN [" & packageTypes & "]"
                End If
            End If

            'Determine tour market selection criteria
            tourMarkets = ""
            If lstTourMarket.Selected(0) = False Then
                For i = 1 To lstTourMarket.ListCount - 1
                    If lstTourMarket.Selected(i) = True Then
                        If Len(tourMarkets) = 0 Then
                            tourMarkets = lstTourMarket.ItemData(i)
                        Else
                            tourMarkets = tourMarkets & ", " & lstTourMarket.ItemData(i)
                        End If
                    End If
                Next i
            End If

            If Trim(tourMarkets) <> "" Then
                If frmCostRes.Tag = "1" Then
                    frmTxt$ = frmTxt$ & " AND {fit_trip_detail_view1.tour_market_id} IN [" & tourMarkets & "]"
                ElseIf frmCostRes.Tag = "2" Then
                    frmTxt$ = frmTxt$ & " AND {fit_trip_detail_supplier.tour_market_id} IN [" & tourMarkets & "]"
                End If
            End If

            'Determine tour classification selection criteria
            tourClassifications = ""
            If lstTourClassification.Selected(0) = False Then
                For i = 1 To lstTourClassification.ListCount - 1
                    If lstTourClassification.Selected(i) = True Then
                        If Len(tourClassifications) = 0 Then
                            tourClassifications = lstTourClassification.ItemData(i)
                        Else
                            tourClassifications = tourClassifications & ", " & lstTourClassification.ItemData(i)
                        End If
                    End If
                Next i
            End If

            If Trim(tourClassifications) <> "" Then
                If frmCostRes.Tag = "1" Then
                    frmTxt$ = frmTxt$ & " AND {fit_trip_detail_view1.tour_classification_id} IN [" & tourClassifications & "]"
                ElseIf frmCostRes.Tag = "2" Then
                    frmTxt$ = frmTxt$ & " AND {fit_trip_detail_supplier.tour_classification_id} IN [" & tourClassifications & "]"
                End If
            End If

            'Include search criteria - departure date of reservations
            If chkSearch(1).Value = 1 Then
                stDate = "Date(" & Year(dtPick(0).Value) & ", " & Month(dtPick(0).Value) & ", " & day(dtPick(0).Value) & ")"
                endDate = "Date(" & Year(dtPick(1).Value) & ", " & Month(dtPick(1).Value) & ", " & day(dtPick(1).Value) & ")"
                If frmCostRes.Tag = "1" Then
                    frmTxt$ = frmTxt$ & " AND {trip_header_view.start_date} IN " & stDate & " TO " & endDate
                ElseIf frmCostRes.Tag = "2" Then
                    frmTxt$ = frmTxt$ & " AND {fit_trip_detail_supplier.detail_date} IN " & stDate & " TO " & endDate
                End If
            End If

            'Include search criteria - reservation numbers
            If chkSearch(0).Value = 1 Then
                If frmCostRes.Tag = "1" Then
                    frmTxt$ = frmTxt$ & " AND {fit_trip_detail_view1.trip_id} IN " & txtTripId(0).Text & " TO " & txtTripId(1).Text
                ElseIf frmCostRes.Tag = "2" Then
                    frmTxt$ = frmTxt$ & " AND {fit_trip_detail_supplier.trip_id} IN " & txtTripId(0).Text & " TO " & txtTripId(1).Text
                End If
            End If

            'Include only unpaid costs
            If chkRptType.Value = 1 Then
                If frmCostRes.Tag = "1" Then
                    frmTxt$ = frmTxt$ & " AND {fit_trip_detail_view1.transaction_number} <=  0"
                ElseIf frmCostRes.Tag = "2" Then
                    frmTxt$ = frmTxt$ & " AND {fit_trip_detail_supplier.transaction_number} <=  0"
                End If
            End If

            'Include zero estimated costs
            If frmCostRes.Tag = "2" Then
                If chkZeroCosts.Value = 0 Then
                    frmTxt$ = frmTxt$ & " AND {fit_trip_detail_supplier.cost} <> 0"
                End If
            End If

            'Set Parameter List
            ReDim param(12)
            param(1) = Trim(cmbCompany.Text)
            If lstOffice.Selected(0) = True Then
                param(2) = vALL
            Else
                param(2) = ""
                For i = 1 To lstOffice.ListCount - 1
                    If lstOffice.Selected(i) = True Then
                        If Len(param(2)) = 0 Then
                            param(2) = Trim(lstOffice.List(i))
                        Else
                            param(2) = param(2) & ", " & Trim(lstOffice.List(i))
                        End If
                    End If
                Next i
            End If
            If lstContractType.Selected(0) = True Then
                param(3) = vALL
            Else
                param(3) = ""
                For i = 1 To lstContractType.ListCount - 1
                    If lstContractType.Selected(i) = True Then
                        If Len(param(3)) = 0 Then
                            param(3) = Trim(lstContractType.List(i))
                        Else
                            param(3) = param(3) & ", " & Trim(lstContractType.List(i))
                        End If
                    End If
                Next i
            End If
            If lstBrand.Selected(0) = True Then
                param(4) = vALL
            Else
                param(4) = ""
                For i = 1 To lstBrand.ListCount - 1
                    If lstBrand.Selected(i) = True Then
                        If Len(param(4)) = 0 Then
                            param(4) = Trim(lstBrand.List(i))
                        Else
                            param(4) = param(4) & ", " & Trim(lstBrand.List(i))
                        End If
                    End If
                Next i
            End If
            If lstPackageType.Selected(0) = True Then
                param(5) = vALL
            Else
                param(5) = ""
                For i = 1 To lstPackageType.ListCount - 1
                    If lstPackageType.Selected(i) = True Then
                        If Len(param(5)) = 0 Then
                            param(5) = Trim(lstPackageType.List(i))
                        Else
                            param(5) = param(5) & ", " & Trim(lstPackageType.List(i))
                        End If
                    End If
                Next i
            End If
            If lstTourMarket.Selected(0) = True Then
                param(6) = vALL
            Else
                param(6) = ""
                For i = 1 To lstTourMarket.ListCount - 1
                    If lstTourMarket.Selected(i) = True Then
                        If Len(param(6)) = 0 Then
                            param(6) = Trim(lstTourMarket.List(i))
                        Else
                            param(6) = param(6) & ", " & Trim(lstTourMarket.List(i))
                        End If
                    End If
                Next i
            End If
            If lstTourClassification.Selected(0) = True Then
                param(7) = vALL
            Else
                param(7) = ""
                For i = 1 To lstTourClassification.ListCount - 1
                    If lstTourClassification.Selected(i) = True Then
                        If Len(param(7)) = 0 Then
                            param(7) = Trim(lstTourClassification.List(i))
                        Else
                            param(7) = param(7) & ", " & Trim(lstTourClassification.List(i))
                        End If
                    End If
                Next i
            End If
            If chkSearch(1).Value = 1 Then
                param(8) = Trim(Format(dtPick(0).Value, gDateFmt))
                param(9) = Trim(Format(dtPick(1).Value, gDateFmt))
            Else
                param(8) = ""
                param(9) = ""
            End If
            If chkSearch(0).Value = 1 Then
                param(10) = Trim(txtTripId(0).Text)
                param(11) = Trim(txtTripId(1).Text)
            Else
                param(10) = ""
                param(11) = ""
            End If
            If lstCurrency.Selected(0) = True Then
                param(12) = vALL
            Else
                param(12) = ""
                For i = 1 To lstCurrency.ListCount - 1
                    If lstCurrency.Selected(i) = True Then
                        If Len(param(12)) = 0 Then
                            param(12) = "'" & Trim(Left(lstCurrency.List(i), InStr(lstCurrency.List(i), "-") - 1)) & "'"
                        Else
                            param(12) = param(12) & ", '" & Trim(Left(lstCurrency.List(i), InStr(lstCurrency.List(i), "-") - 1)) & "'"
                        End If
                    End If
                Next i
            End If

            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""

            If frmCostRes.Tag = "1" Then
                'Unpaid Costs only
                If chkRptType.Value = 1 Then
                    rptTitle = "Unpaid Resource Costs By Reservation"
                Else
                    rptTitle = "All Resource Costs By Reservation"
                End If
                rptName = gRPTDIR & "costByRes.rpt"
            ElseIf frmCostRes.Tag = "2" Then
                'Unpaid Costs only
                If chkRptType.Value = 1 Then
                    rptTitle = "Cost Summary Report (Unpaid Resources)"
                Else
                    rptTitle = "Cost Summary Report (Paid/Unpaid Resources)"
                End If
                rptName = gRPTDIR & "CostSummary.rpt"
            End If

        End If

        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    Else
        Unload Me
    End If

End Sub

Private Sub Form_Activate()

    If activate_flag = True Then
        fmeTour.Visible = False
        chkZeroCosts.Visible = True
        chkOtherServices.Visible = False
        chkSearch(1).Value = 1
        chkSearch(0).Value = 0
        chkSearch(2).Value = 0
        txtTripId(0).enabled = False
        txtTripId(1).enabled = False
        If frmCostRes.Tag = "1" Then    'Cost Breakdown By Reservation
            chkSearch(1).Caption = "Search By Departure Date"
            chkZeroCosts.Visible = False
        ElseIf frmCostRes.Tag = "2" Then    'Summary Costs(paid/unpaid)
            chkSearch(1).Caption = "Search By Service Date"
        ElseIf frmCostRes.Tag = "3" Then    'Schedule of Paid/Unpaid Suppliers
            fmeTour.Visible = True
            chkSearch(0).Value = 0
            chkSearch(1).Value = 0
            chkSearch(1).Caption = "Search By Departure Date"
            chkSearch(2).Value = 1
            chkOtherServices.Visible = True
        End If
        activate_flag = False
    End If
End Sub

Private Sub Form_Load()

    Loading = True

    txtSQL = "SELECT company_code, company_name FROM company ORDER by company_name"
    txtSQL = txtSQL & "; SELECT office_id, office_name FROM office WHERE office.company_code = " & gCoID & " ORDER BY office_name"
    txtSQL = txtSQL & "; SELECT id, description FROM lookup WHERE type='CONTRACT TYPE' AND id NOT IN (0, 3, 6, 9, 11) ORDER BY description"
    txtSQL = txtSQL & "; SELECT DISTINCT 0, currency_code + ' - ' + description FROM curr WHERE currency_type = 2 AND base_currency = '" & gCurr & "' ORDER by currency_code + ' - ' + description"
    txtSQL = txtSQL & "; SELECT id, description FROM lookup WHERE type='BRAND TYPE' AND id > 0 ORDER BY description"
    txtSQL = txtSQL & "; SELECT id, description FROM lookup WHERE type='PACKAGE TYPE' AND id > 1 ORDER BY description"
    txtSQL = txtSQL & "; SELECT id, description FROM lookup WHERE type='TOUR MARKET TYPE' AND id > 0 ORDER BY description"
    txtSQL = txtSQL & "; SELECT id, description FROM lookup WHERE type='TOUR CLASSIFICATION TYPE' AND id > 0 ORDER BY description"
    
    'Load company combo box
    Call LoadBox(cmbCompany, txtSQL, 0)
    Call ChooseItem(cmbCompany, gCoID)
    'Load office list box
    Call LoadBox_wText2(lstOffice, RECSET(4).NextRecordset, 0, vALL)
    'Load contract type list box
    Call LoadBox_wText2(lstContractType, RECSET(4).NextRecordset, 0, vALL)
    'Load currency list box
    Call LoadBox_wText2(lstCurrency, RECSET(4).NextRecordset, 0, vALL)
    'Load brand combo box
    Call LoadBox_wText2(lstBrand, RECSET(4).NextRecordset, 0, vALL)
    'Load product type combo box(ignore sub-packages)
    Call LoadBox_wText2(lstPackageType, RECSET(4).NextRecordset, 0, vALL)
    'Load tour market combo box
    Call LoadBox_wText2(lstTourMarket, RECSET(4).NextRecordset, 0, vALL)
    'Load tour class combo box
    Call LoadBox_wText2(lstTourClassification, RECSET(4).NextRecordset, 0, vALL)
        
    lstOffice.Selected(0) = True
    lstContractType.Selected(0) = True
    lstCurrency.Selected(0) = True
    lstBrand.Selected(0) = True
    lstPackageType.Selected(0) = True
    lstTourMarket.Selected(0) = True
    lstTourClassification.Selected(0) = True
        
    dtPick(0).Format = dtpCustom
    dtPick(0).CustomFormat = gDateFmt
    dtPick(0).Value = Format(Now, gDateFmt)
    dtPick(1).Format = dtpCustom
    dtPick(1).CustomFormat = gDateFmt
    dtPick(1).Value = Format(Now, gDateFmt)
        
    fme(1).ZOrder 0
    fme2(1).ZOrder 0

    activate_flag = True
    Loading = False
    
    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub lstBrand_Click()
Dim i As Integer
    
    If lstBrand.ListIndex = 0 Then
        For i = 1 To lstBrand.ListCount - 1
            lstBrand.Selected(i) = False
        Next i
    Else
        lstBrand.Selected(0) = False
    End If

End Sub


Private Sub lstContractType_Click()
Dim i As Integer
    
    If lstContractType.ListIndex = 0 Then
        For i = 1 To lstContractType.ListCount - 1
            lstContractType.Selected(i) = False
        Next i
    Else
        lstContractType.Selected(0) = False
    End If

End Sub

Private Sub lstCurrency_Click()
Dim i As Integer
    
    If lstCurrency.ListIndex = 0 Then
        For i = 1 To lstCurrency.ListCount - 1
            lstCurrency.Selected(i) = False
        Next i
    Else
        lstCurrency.Selected(0) = False
    End If

End Sub

Private Sub lstOffice_Click()
Dim i As Integer
    
    If lstOffice.ListIndex = 0 Then
        For i = 1 To lstOffice.ListCount - 1
            lstOffice.Selected(i) = False
        Next i
    Else
        lstOffice.Selected(0) = False
    End If

End Sub

Private Sub lstPackageType_Click()
Dim i As Integer
    
    If lstPackageType.ListIndex = 0 Then
        For i = 1 To lstPackageType.ListCount - 1
            lstPackageType.Selected(i) = False
        Next i
    Else
        lstPackageType.Selected(0) = False
    End If

End Sub

Private Sub lstTourClassification_Click()
Dim i As Integer
    
    If lstTourClassification.ListIndex = 0 Then
        For i = 1 To lstTourClassification.ListCount - 1
            lstTourClassification.Selected(i) = False
        Next i
    Else
        lstTourClassification.Selected(0) = False
    End If

End Sub

Private Sub lstTourMarket_Click()
Dim i As Integer
    
    If lstTourMarket.ListIndex = 0 Then
        For i = 1 To lstTourMarket.ListCount - 1
            lstTourMarket.Selected(i) = False
        Next i
    Else
        lstTourMarket.Selected(0) = False
    End If
End Sub


Private Sub TabStrip1_Click()
Dim x As Integer

    fme(TabStrip1.SelectedItem.Index).ZOrder 0
    For x = 1 To 4
        If x = TabStrip1.SelectedItem.Index Then
            fme(x).enabled = True
            fme(x).Visible = True
        Else
            fme(x).enabled = False
            fme(x).Visible = False
        End If
    Next x
End Sub

Private Sub TabStrip2_Click()
Dim x As Integer

    fme2(TabStrip2.SelectedItem.Index).ZOrder 0
    For x = 1 To 3
        If x = TabStrip2.SelectedItem.Index Then
            fme2(x).enabled = True
            fme2(x).Visible = True
        Else
            fme2(x).enabled = False
            fme2(x).Visible = False
        End If
    Next x
End Sub
