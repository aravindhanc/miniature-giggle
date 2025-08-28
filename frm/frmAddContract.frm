VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAddContract 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Contract"
   ClientHeight    =   10365
   ClientLeft      =   45
   ClientTop       =   615
   ClientWidth     =   8325
   Icon            =   "frmAddContract.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   10365
   ScaleWidth      =   8325
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkPrintClubLevel 
      Caption         =   "Print Club Level"
      Height          =   255
      Left            =   1560
      TabIndex        =   51
      Top             =   2400
      Width           =   2415
   End
   Begin VB.CheckBox chkIndicativePricing 
      Caption         =   "Indicative Pricing"
      Height          =   255
      Left            =   1560
      TabIndex        =   45
      Top             =   2040
      Width           =   1575
   End
   Begin VB.Frame fraContractValueRanges 
      Caption         =   "Contract Value Range"
      Height          =   615
      Left            =   1560
      TabIndex        =   44
      Top             =   2760
      Width           =   4695
      Begin VB.TextBox txtContractMax 
         Height          =   285
         Left            =   2040
         MaxLength       =   6
         TabIndex        =   49
         Top             =   240
         Width           =   735
      End
      Begin VB.TextBox txtContractMin 
         Height          =   285
         Left            =   720
         MaxLength       =   6
         TabIndex        =   46
         Top             =   240
         Width           =   735
      End
      Begin VB.Label labMax 
         Caption         =   "Max"
         Height          =   255
         Left            =   1680
         TabIndex        =   48
         Top             =   240
         Width           =   375
      End
      Begin VB.Label labMin 
         Caption         =   "Min"
         Height          =   255
         Left            =   360
         TabIndex        =   47
         Top             =   240
         Width           =   375
      End
   End
   Begin VB.TextBox txtShipCode 
      Height          =   285
      Left            =   7440
      MaxLength       =   2
      TabIndex        =   42
      Top             =   480
      Width           =   495
   End
   Begin VB.CheckBox chkPrintContactInfo 
      Caption         =   "Print Contact Info."
      Height          =   252
      Left            =   4080
      TabIndex        =   41
      Top             =   2040
      Width           =   2292
   End
   Begin VB.CheckBox chkPrintPenSenCardNo 
      Caption         =   "Print Pen/Sen Card No."
      Height          =   252
      Left            =   4080
      TabIndex        =   40
      Top             =   1680
      Width           =   2172
   End
   Begin VB.CheckBox chkPrintSabrePNR 
      Caption         =   "Print Sabre PNR"
      Height          =   372
      Left            =   4080
      TabIndex        =   39
      Top             =   1215
      Width           =   1812
   End
   Begin VB.CheckBox chkPrintFlightDetails 
      Caption         =   "Print Flight Details"
      Height          =   252
      Left            =   4080
      TabIndex        =   38
      Top             =   860
      Width           =   2172
   End
   Begin VB.CheckBox chkPrintOPRefNo 
      Caption         =   "Print OP Ref No."
      Height          =   252
      Left            =   1560
      TabIndex        =   37
      Top             =   1680
      Width           =   2292
   End
   Begin VB.CheckBox chkPrintPassportDetails 
      Caption         =   "Print Passport Details"
      Height          =   375
      Left            =   1560
      TabIndex        =   36
      Top             =   1215
      Width           =   2175
   End
   Begin VB.CheckBox chkPaxWeight 
      Caption         =   "Pax Weight Required"
      Height          =   375
      Left            =   1560
      TabIndex        =   3
      Top             =   860
      Width           =   2175
   End
   Begin VB.ComboBox cmbSupplierContact 
      Height          =   315
      Left            =   1560
      Style           =   2  'Dropdown List
      TabIndex        =   6
      Top             =   4275
      Width           =   4695
   End
   Begin VB.ComboBox cmbDept 
      Height          =   315
      Left            =   1560
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   3885
      Width           =   4695
   End
   Begin VB.ComboBox cmbOffice 
      Height          =   315
      Left            =   1560
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   3480
      Width           =   4695
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   765
      Left            =   0
      ScaleHeight     =   765
      ScaleWidth      =   8325
      TabIndex        =   31
      Top             =   9600
      Width           =   8325
      Begin VB.CommandButton btnsel 
         Caption         =   "Save"
         Height          =   375
         Index           =   0
         Left            =   3720
         Style           =   1  'Graphical
         TabIndex        =   29
         Top             =   240
         Width           =   1215
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "Close"
         Height          =   375
         Index           =   3
         Left            =   5040
         Style           =   1  'Graphical
         TabIndex        =   30
         Top             =   240
         Width           =   1215
      End
   End
   Begin VB.Frame fraDetails 
      Caption         =   "Contract Details"
      Height          =   4890
      Left            =   120
      TabIndex        =   20
      Top             =   4680
      Width           =   7815
      Begin VB.CheckBox chkExcludeFromCostUpdate 
         Caption         =   "Exclude From Cost Update"
         Height          =   195
         Left            =   4800
         TabIndex        =   50
         Top             =   240
         Width           =   2535
      End
      Begin VB.CheckBox chkItin 
         Caption         =   "Do not show on itinerary"
         Height          =   225
         Left            =   1440
         TabIndex        =   7
         Top             =   240
         Width           =   3015
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   1785
         Index           =   3
         Left            =   1440
         MaxLength       =   255
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   18
         Tag             =   "comments"
         Top             =   2985
         Width           =   6225
      End
      Begin MSComCtl2.DTPicker dtItem 
         Height          =   315
         Index           =   0
         Left            =   1440
         TabIndex        =   8
         Top             =   525
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         Format          =   80019457
         CurrentDate     =   36976
      End
      Begin VB.ComboBox cmbStatus 
         Height          =   315
         Left            =   1440
         Style           =   2  'Dropdown List
         TabIndex        =   17
         Top             =   2625
         Width           =   3705
      End
      Begin VB.ComboBox cmbCity 
         Height          =   315
         Left            =   1440
         TabIndex        =   16
         Top             =   2265
         Width           =   4665
      End
      Begin VB.ComboBox cmbCtry 
         Height          =   315
         Left            =   1440
         TabIndex        =   15
         Top             =   1905
         Width           =   4665
      End
      Begin VB.CheckBox chkCmbo 
         Caption         =   "Yes"
         Height          =   255
         Left            =   1440
         TabIndex        =   11
         Top             =   1245
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         DataField       =   "SIC"
         DataSource      =   "DataCtl(0)"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   4
         Left            =   3480
         TabIndex        =   12
         Text            =   "0"
         Top             =   1245
         Visible         =   0   'False
         Width           =   1185
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         DataField       =   "SIC"
         DataSource      =   "DataCtl(0)"
         Enabled         =   0   'False
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   7
         Left            =   6360
         TabIndex        =   14
         Top             =   1560
         Width           =   1305
      End
      Begin VB.ComboBox cmbCur 
         Height          =   315
         Left            =   1440
         Style           =   2  'Dropdown List
         TabIndex        =   10
         Top             =   885
         Width           =   3255
      End
      Begin VB.ComboBox cmbUsr 
         Height          =   315
         Left            =   1440
         Style           =   2  'Dropdown List
         TabIndex        =   13
         Top             =   1545
         Width           =   4665
      End
      Begin MSComCtl2.DTPicker dtItem 
         Height          =   315
         Index           =   1
         Left            =   3240
         TabIndex        =   9
         Top             =   525
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         Format          =   80019457
         CurrentDate     =   36976
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         Caption         =   "Commen&ts:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   11
         Left            =   240
         TabIndex        =   34
         Tag             =   "1"
         Top             =   2985
         Width           =   1095
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Cit&y:"
         Height          =   255
         Index           =   6
         Left            =   960
         TabIndex        =   28
         Top             =   2265
         Width           =   375
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "C&ountry:"
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   27
         Top             =   1905
         Width           =   1215
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Combination:"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   24
         Top             =   1245
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Min # S&upplier:"
         Height          =   255
         Index           =   10
         Left            =   2280
         TabIndex        =   25
         Top             =   1245
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Currency:"
         Height          =   255
         Index           =   12
         Left            =   120
         TabIndex        =   23
         Top             =   885
         Width           =   1215
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Begin/End Date:"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   21
         Top             =   525
         Width           =   1215
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "&Status:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   4
         Left            =   240
         TabIndex        =   22
         Tag             =   "3"
         Top             =   2625
         Width           =   1095
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "&Creator/Date:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   3
         Left            =   240
         TabIndex        =   26
         Tag             =   "5"
         Top             =   1545
         Width           =   1095
      End
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      DataField       =   "SIC"
      DataSource      =   "DataCtl(0)"
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   0
      Left            =   1560
      MaxLength       =   150
      TabIndex        =   1
      Top             =   120
      Width           =   6345
   End
   Begin VB.ComboBox cmbType 
      Height          =   315
      Left            =   1560
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   460
      Width           =   4695
   End
   Begin VB.Label lblShipCode 
      Caption         =   "Ship Code"
      Height          =   255
      Left            =   6600
      TabIndex        =   43
      Top             =   495
      Width           =   855
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Auto Send to Supplier Contact:"
      Height          =   495
      Index           =   13
      Left            =   240
      TabIndex        =   35
      Top             =   4185
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Department:"
      Height          =   255
      Index           =   9
      Left            =   240
      TabIndex        =   33
      Top             =   3915
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Operating Office:"
      Height          =   255
      Index           =   7
      Left            =   240
      TabIndex        =   32
      Top             =   3510
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Contract &Type:"
      Height          =   255
      Index           =   8
      Left            =   240
      TabIndex        =   19
      Top             =   490
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Contract &Name:"
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   1215
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Save"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "Save &As"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   3
      End
   End
End
Attribute VB_Name = "frmAddContract"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' ****************************************************************
' dc-mod    APP-1741    2014-02-15      Add new flags to Transfer Contracts to print weight and pre tour contact
' kt-mod    APP-3242    2016-01-28      Add a new field to Cruise Contacts to store a 2 letter ship code
' kt-mod    APP-4484    2016-12-22      Air Indicative Pricing Invoice Change
' kt-mod    APP-4595    2017-02-08      Min Max Air Business Class range on Ody Admin Contract Screen
' kt-mod    APP-5002    2017-08-30      Bookings that contain a contract that requires a Real Cost to be entered, but Zero cost in the contract,
'                                       are having the variable Real Costs wiped out to zero due to Sunday Night cost update program.
' kt-mod    APP-4215    2017-12-07      Pax Travel Club Status on Rooming Lists, Flag Contract
' ****************************************************************

Dim Loading As Integer
Dim bFlag As Boolean
Dim cmbOfficeLoad As Boolean
Dim cmbDeptLoad As Boolean
Dim orig_status As String

Private Sub btnsel_Click(Index As Integer)
     
     flemnu_Click (Index)
     
End Sub

Private Sub chkCmbo_Click()
    
    If chkCmbo.Value = 1 Then
        txtItem(4).enabled = True
    Else
        txtItem(4).enabled = False
    End If
    
    If Loading Then Exit Sub
    btnsel(0).enabled = True
    flemnu(0).enabled = True
    
End Sub



Private Sub chkIndicativePricing_Click()

    If chkIndicativePricing = 1 Then
        fraContractValueRanges.enabled = True
        txtContractMin.enabled = True
        txtContractMax.enabled = True
        txtContractMax.enabled = True
        txtContractMin.enabled = True
        labMin.enabled = True
        labMax.enabled = True
    Else
        fraContractValueRanges.enabled = False
        txtContractMin.enabled = False
        txtContractMax.enabled = False
        txtContractMin.enabled = False
        txtContractMax.enabled = False
        labMin.enabled = False
        labMax.enabled = False
        txtContractMin.Text = 0
        txtContractMax.Text = 0
        chkIndicativePricing.Value = 0
    End If
End Sub

Private Sub cmbCity_Click()

    If Loading Then Exit Sub
    
    btnsel(0).enabled = True
    flemnu(0).enabled = True

End Sub

Private Sub cmbCity_KeyPress(KeyAscii As Integer)
    Dim txtSQL$
    If Loading Then Exit Sub
    If KeyAscii = 13 Then
        If cmbCity.ListIndex >= 0 Then Exit Sub
        If Len(Trim$(cmbCtry.Text)) <= 0 Then Exit Sub
        If Len(Trim$(cmbCity.Text)) <= 0 Then Exit Sub
        txtSQL$ = "SELECT city_id, city_name FROM city WHERE country_id = " & cmbCtry.ItemData(cmbCtry.ListIndex) & " AND city_name LIKE '" & Trim$(FixQuote(cmbCity.Text)) & "%' ORDER BY city_name"
        'Select the first item in the list
        Call LoadBox_wText(cmbCity, txtSQL$, 1, "[None]")
    End If

End Sub

Private Sub cmbCity_LostFocus()
    Dim txtSQL$
    If Loading Then Exit Sub
    If cmbCity.ListIndex >= 0 Then Exit Sub
    If Len(Trim$(cmbCtry.Text)) <= 0 Or Len(Trim$(cmbCity.Text)) <= 0 Then
        cmbCity.clear
        Exit Sub
    End If
    txtSQL$ = "SELECT city_id, city_name FROM city WHERE country_id = " & cmbCtry.ItemData(cmbCtry.ListIndex) & " AND city_name LIKE '" & Trim$(FixQuote(cmbCity.Text)) & "%' ORDER BY city_name"
    'Select the first item in the list
    Call LoadBox_wText(cmbCity, txtSQL$, 1, "[None]")
End Sub

Private Sub cmbCtry_Click()
    If Loading Then Exit Sub
    
    btnsel(0).enabled = True
    flemnu(0).enabled = True
    
End Sub


Private Sub cmbCtry_KeyPress(KeyAscii As Integer)
    Dim txtSQL$
    If Loading Then Exit Sub
    If KeyAscii = 13 Then
        If cmbCtry.ListIndex >= 0 Then Exit Sub
        If Len(Trim$(cmbCtry.Text)) <= 0 Then Exit Sub
        txtSQL$ = "SELECT DISTINCT country_id, rtrim(country_name) FROM country WHERE country_name like '" & Trim$(FixQuote(cmbCtry.Text)) & "%' ORDER by rtrim(country_name)"
        Call LoadBox(cmbCtry, txtSQL$, 0)
    End If
End Sub

Private Sub cmbCtry_LostFocus()
    Dim txtSQL$
    If Loading Then Exit Sub
    If cmbCtry.ListIndex >= 0 Then Exit Sub
    If Len(Trim$(cmbCtry.Text)) <= 0 Then Exit Sub
    txtSQL$ = "SELECT DISTINCT country_id, rtrim(country_name) FROM country WHERE country_name like '" & Trim$(FixQuote(cmbCtry.Text)) & "%' ORDER by rtrim(country_name)"
    Call LoadBox(cmbCtry, txtSQL$, 0)

End Sub

Private Sub cmbCur_Click()
    
    If Loading Then Exit Sub
    
    btnsel(0).enabled = True
    flemnu(0).enabled = True
    

End Sub

Private Sub cmbDept_Click()
    
    If Loading Then Exit Sub
    
    btnsel(0).enabled = True
    flemnu(0).enabled = True
    

End Sub

Private Sub cmbDept_DropDown()
Dim prevDept As Integer
Dim txtSQL$

'    If cmbDeptLoad = False Then
       If Trim$(cmbOffice.Text) <> "" Then
            'Save value of previous entry
            prevDept = 0
            If cmbDept.ListIndex > -1 Then
                If cmbDept.ItemData(cmbDept.ListIndex) > 0 Then
                    prevDept = cmbDept.ItemData(cmbDept.ListIndex)
                End If
            End If
            cmbDeptLoad = True
            txtSQL$ = "SELECT department_id, department FROM department WHERE office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " ORDER BY department"
            Call LoadBox(cmbDept, txtSQL$, 0)
            'Reset to previous selection
             Call ChooseItem(cmbDept, prevDept)
        End If
'    End If
End Sub

Private Sub cmbDept_KeyDown(KeyCode As Integer, Shift As Integer)
Dim prevDept As Integer
Dim txtSQL$

    'If cmbDeptLoad = False Then
       If Trim$(cmbOffice.Text) <> "" Then
            'Save value of previous entry
            prevDept = 0
            If cmbDept.ListIndex > -1 Then
                If cmbDept.ItemData(cmbDept.ListIndex) > 0 Then
                    prevDept = cmbDept.ItemData(cmbDept.ListIndex)
                End If
            End If
            cmbDeptLoad = True
            txtSQL$ = "SELECT department_id, department FROM department WHERE office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " ORDER BY department"
            Call LoadBox(cmbDept, txtSQL$, 0)
            'Reset to previous selection
            Call ChooseItem(cmbDept, prevDept)
        End If
    'End If
End Sub

Private Sub cmbOffice_Change()
    
    If Loading Then Exit Sub
    
    btnsel(0).enabled = True
    flemnu(0).enabled = True
    
End Sub

Private Sub cmbOffice_Click()
    
    If Loading Then Exit Sub
    
    btnsel(0).enabled = True
    flemnu(0).enabled = True
    
End Sub

Private Sub cmbOffice_DropDown()
Dim prevOffice As Integer
Dim txtSQL$
    If cmbOfficeLoad = False Then
        'Save value of previous entry
        prevOffice = 0
        If cmbOffice.ListIndex > -1 Then
            If cmbOffice.ItemData(cmbOffice.ListIndex) > 0 Then
                prevOffice = cmbOffice.ItemData(cmbOffice.ListIndex)
            End If
        End If
        cmbOfficeLoad = True
        txtSQL$ = "SELECT office_id, office_name FROM office WHERE company_code = " & gCoID & " ORDER BY office_name"
        Call LoadBox(cmbOffice, txtSQL$, 0)
        'Reset to previous selection
         Call ChooseItem(cmbOffice, prevOffice)
    End If

End Sub

Private Sub cmbOffice_KeyDown(KeyCode As Integer, Shift As Integer)
Dim prevOffice As Integer
Dim txtSQL$
    If cmbOfficeLoad = False Then
        'Save value of previous entry
        prevOffice = 0
        If cmbOffice.ListIndex > -1 Then
            If cmbOffice.ItemData(cmbOffice.ListIndex) > 0 Then
                prevOffice = cmbOffice.ItemData(cmbOffice.ListIndex)
            End If
        End If
        cmbOfficeLoad = True
        txtSQL$ = "SELECT office_id, office_name FROM office WHERE company_code = " & gCoID & " ORDER BY office_name"
        Call LoadBox(cmbOffice, txtSQL$, 0)
        'Reset to previous selection
        Call ChooseItem(cmbOffice, prevOffice)
    End If
End Sub

Private Sub cmbStatus_Click()
    
    Select Case cmbStatus.ListIndex
    Case 0:
        btnsel(0).Tag = "L"
    Case 1:
        btnsel(0).Tag = "P"
    Case 2:
        btnsel(0).Tag = "S"
    Case 3:
        btnsel(0).Tag = "I"
    Case 4:
        btnsel(0).Tag = "C"
    End Select
    
    If Loading Then Exit Sub
    
    btnsel(0).enabled = True
    flemnu(0).enabled = True
                
End Sub


Private Sub cmbType_Click()
    
    If Loading Then Exit Sub
    
    btnsel(0).enabled = True
    flemnu(0).enabled = True
    
    chkPrintPassportDetails.Visible = True
    chkPaxWeight.Visible = False
    chkPrintOPRefNo.Visible = False
    chkPrintFlightDetails.Visible = False
    chkPrintSabrePNR.Visible = False
    chkPrintPenSenCardNo.Visible = False
    fraContractValueRanges.enabled = False ' APP-4594
    txtContractMin.enabled = False ' APP-4594
    txtContractMax.enabled = False ' APP-4594
    chkIndicativePricing.enabled = False
    fraContractValueRanges.enabled = False
    txtContractMin.enabled = False
    txtContractMax.enabled = False
    txtContractMin.enabled = False
    txtContractMax.enabled = False
    labMin.enabled = False
    labMax.enabled = False
    txtContractMin.Text = 0
    txtContractMax.Text = 0
    chkIndicativePricing.enabled = False
    chkIndicativePricing.Value = 0
    chkItin.Visible = False
    lblShipCode.enabled = False
    txtShipCode.enabled = False
    ' dc-mod APP-1741
    chkPrintContactInfo.Visible = False
    ' end
    chkPrintClubLevel.Visible = False ' APP-4215
    If cmbType.ListIndex <> -1 Then
        Select Case cmbType.ItemData(cmbType.ListIndex)
            Case 2
                chkPrintSabrePNR.Visible = True
                chkPrintOPRefNo.Visible = True
                ' dc-mod APP-1741
                chkPaxWeight.Visible = True
                chkPrintContactInfo.Visible = True
                ' end
            Case 5
                chkPaxWeight.Visible = True
                chkPrintOPRefNo.Visible = True
                chkIndicativePricing.enabled = True
'                fraContractValueRanges.enabled = True ' APP-4594
'                txtContractMin.enabled = True ' APP-4594
'                txtContractMax.enabled = True ' APP-4594
            ' APP-4215 Start
            Case 8, 12
                chkPrintFlightDetails.Visible = True
                chkPrintPenSenCardNo.Visible = True
                chkItin.Visible = True
            Case 10
                chkPrintFlightDetails.Visible = True
                chkPrintPenSenCardNo.Visible = True
                chkItin.Visible = True
                lblShipCode.enabled = True
                txtShipCode.enabled = True
            Case 1
                chkPrintFlightDetails.Visible = True
                chkPrintPenSenCardNo.Visible = True
                chkItin.Visible = True
                chkPrintClubLevel.Visible = True
                chkPrintClubLevel.Value = 1
            ' APP-4215 End
        End Select
    End If
    
' APP-4594 Start
    chkIndicativePricing_Click
'    If cmbType.ItemData(cmbType.ListIndex) = 5 Then
'    'If chkIndicativePricing = 1 Then
'        fraContractValueRanges.enabled = True
'        txtContractMin.enabled = True
'        txtContractMax.enabled = True
'        txtContractMax.enabled = True
'        txtContractMin.enabled = True
'        labMin.enabled = True
'        labMax.enabled = True
'        chkIndicativePricing.enabled = True
'    Else
'        fraContractValueRanges.enabled = False
'        txtContractMin.enabled = False
'        txtContractMax.enabled = False
'        txtContractMin.enabled = False
'        txtContractMax.enabled = False
'        labMin.enabled = False
'        labMax.enabled = False
'        txtContractMin.Text = 0
'        txtContractMax.Text = 0
'        chkIndicativePricing.enabled = False
'        chkIndicativePricing.Value = 0
'    End If

' APP-4594 End
End Sub

Private Sub cmbType_LostFocus()
Dim txtSQL$

    If Loading Then Exit Sub
            
    btnsel(0).enabled = True
    flemnu(0).enabled = True

            
End Sub

Private Sub cmbUsr_Click()

    If Loading Then Exit Sub
    
    btnsel(0).enabled = True
    flemnu(0).enabled = True
    
End Sub

Private Sub dtItem_Change(Index As Integer)

    If Loading Then Exit Sub
    
    btnsel(0).enabled = True
    flemnu(0).enabled = True
    
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$
Dim cnct As Long
Dim cntName$
Dim sup$
Dim allt$
Dim resp As Integer
Dim rcds&
Dim Office As Integer
Dim dept As Integer
Dim cib     As New clsInputBox
Dim i As Integer
Dim m       As VbMsgBoxResult
Dim copyPricing As Boolean
    
    If Val(txtContractMin.Text) > Val(txtContractMax.Text) Then
        Call MsgBox("Contract Value Range MIN > MAX.", vbExclamation, GetAppTitle)
        Exit Sub
    End If
        
    Select Case Index
    Case 0:     'Save
        If Len(Trim$(txtItem(0).Text)) <= 0 Then
            Call MsgBox("A Contract Name must be entered before Saving.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        If Len(Trim$(cmbCtry.Text)) <= 0 Then
            Call MsgBox("A Country must be selected.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        If Len(Trim$(cmbCity.Text)) <= 0 Then
            Call MsgBox("A City must be selected.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        If cmbOffice.ListIndex < 0 Then
            Call MsgBox("An Office must be selected.", vbExclamation, GetAppTitle)
            Exit Sub
        ElseIf cmbOffice.ItemData(cmbOffice.ListIndex) < 1 Then
            Call MsgBox("An Office must be selected.", vbExclamation, GetAppTitle)
            Exit Sub
        Else
            Office = cmbOffice.ItemData(cmbOffice.ListIndex)
        End If
        
        If cmbDept.ListIndex < 0 Then
            Call MsgBox("A Department must be selected.", vbExclamation, GetAppTitle)
            Exit Sub
        ElseIf cmbDept.ItemData(cmbDept.ListIndex) < 1 Then
            Call MsgBox("A Department must be selected.", vbExclamation, GetAppTitle)
            Exit Sub
        Else
            dept = cmbDept.ItemData(cmbDept.ListIndex)
        End If
        
        'Ensure that there are valid departure dates before allowing contract to be on sale
        If (btnsel(0).Tag = "S") Or (btnsel(0).Tag = "I") Then
            txtSQL = "select count(contract_id) as reccount from contract_price where contract_id = " & Me.Tag & " and (end_date >= getdate() or getdate() between start_date and end_date)"
            If ATTEMPT(1, QUERY, txtSQL$, False) > 0 Then
                If CLng(RECSET(1)("reccount")) <= 0 Then
                    Call MsgBox("Contract cannot be put on sale as there are no valid departure dates/prices.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
            End If
        End If
        
        'Have a reminder come up whenever a contract is put on sale regarding passenger itineraries
        If (btnsel(0).Tag = "S") Or (btnsel(0).Tag = "I") And (orig_status <> "S" And orig_status <> "I") Then
            Call MsgBox("Contract is On Sale, please check if an Itinerary is required.", vbExclamation, GetAppTitle)
        End If
        
        ' If the option boxes are not visable, clear the value
        
        If chkPaxWeight.Visible = False Then chkPaxWeight.Value = False
        If chkPrintPassportDetails.Visible = False Then chkPrintPassportDetails.Value = False
        If chkPrintOPRefNo.Visible = False Then chkPrintOPRefNo.Value = False
        If chkPrintFlightDetails.Visible = False Then chkPrintFlightDetails.Value = False
        If chkPrintSabrePNR.Visible = False Then chkPrintSabrePNR.Value = False
        If chkPrintPenSenCardNo.Visible = False Then chkPrintPenSenCardNo.Value = False
        ' dc-mod APP-1741
        If chkPrintContactInfo.Visible = False Then chkPrintContactInfo.Value = False
        ' end
        If chkPrintClubLevel.Visible = False Then chkPrintClubLevel.Value = False ' APP-4215
        If gMODIFY Then
            ' dc-mod APP-1741 kt APP-5002, APP-4215
            If cmbUsr.ListIndex > -1 Then
                ' APP-4484 Start, APP-4595 Start
                txtSQL$ = "UPDATE contract SET supplier_code = " & cmbType.ItemData(cmbType.ListIndex) & ", description = '" & FixQuote(txtItem(0).Text) & "', start_date = '" & Format(dtItem(0).Value, gDateFmt) & "', end_date = '" & Format(dtItem(1).Value, gDateFmt) & "', combination = " & chkCmbo.Value & ", creator_id = '" & FixQuote(Trim$(cmbUsr.Text)) & "', create_date = '" & txtItem(7).Text & "', currency_code = '" & Left$(cmbCur.Text, InStr(cmbCur.Text, "-") - 1) & "', "
                txtSQL$ = txtSQL$ & " min_comb = " & txtItem(4).Text & ", status1 = '" & btnsel(0).Tag & "', country_id = " & cmbCtry.ItemData(cmbCtry.ListIndex) & ", city_id = " & cmbCity.ItemData(cmbCity.ListIndex) & ", office_id = " & Office & ", department_id = " & dept & ", last_modify_date = '" & Format(Now, gDateFmt) & "', contract_comments = '" & FixQuote(Trim(txtItem(3).Text)) & "', hide_itin = '" & chkItin.Value & "', supplier_contact = " & cmbSupplierContact.ItemData(cmbSupplierContact.ListIndex) & ", pax_weight = " & chkPaxWeight.Value & ", print_passport_details = " & chkPrintPassportDetails.Value & ", PrintOPRefNo = " & chkPrintOPRefNo.Value & ", PrintFlightDetails = " & chkPrintFlightDetails.Value & ", PrintSabrePNR = " & chkPrintSabrePNR.Value & ", PrintPenSenCardNo = " & chkPrintPenSenCardNo.Value & ", PrintContactInfo = " & chkPrintContactInfo.Value & ", Ship_code = '" & txtShipCode.Text & "', IndicativePricing = " & chkIndicativePricing.Value _
                & ", IndicativePricingMin = " & Val(txtContractMin.Text) & ", IndicativePricingMax = " & Val(txtContractMax.Text) & ", ExcludeWeeklyCostUpdate = " & chkExcludeFromCostUpdate.Value & ", PrintClubLevel = " & chkPrintClubLevel.Value & " WHERE contract_id = " & Me.Tag
            Else
                txtSQL$ = "UPDATE contract SET supplier_code = " & cmbType.ItemData(cmbType.ListIndex) & ", description = '" & FixQuote(txtItem(0).Text) & "', start_date = '" & Format(dtItem(0).Value, gDateFmt) & "', end_date = '" & Format(dtItem(1).Value, gDateFmt) & "', combination = " & chkCmbo.Value & ", creator_id = '" & FixQuote(cmbUsr.Tag) & "', create_date = '" & txtItem(7).Text & "', currency_code = '" & Left$(cmbCur.Text, InStr(cmbCur.Text, "-") - 1) & "', "
                txtSQL$ = txtSQL$ & " min_comb = " & txtItem(4).Text & ", status1 = '" & btnsel(0).Tag & "', country_id = " & cmbCtry.ItemData(cmbCtry.ListIndex) & ", city_id = " & cmbCity.ItemData(cmbCity.ListIndex) & ", office_id = " & Office & ", department_id = " & dept & ", last_modify_date = '" & Format(Now, gDateFmt) & "', contract_comments = '" & FixQuote(Trim(txtItem(3).Text)) & "', hide_itin = '" & chkItin.Value & "', supplier_contact = " & cmbSupplierContact.ItemData(cmbSupplierContact.ListIndex) & ", pax_weight = " & chkPaxWeight.Value & ", print_passport_details = " & chkPrintPassportDetails.Value & ", PrintOPRefNo = " & chkPrintOPRefNo.Value & ", PrintFlightDetails = " & chkPrintFlightDetails.Value & ", PrintSabrePNR = " & chkPrintSabrePNR.Value & ", PrintPenSenCardNo = " & chkPrintPenSenCardNo.Value & ", PrintContactInfo = " & chkPrintContactInfo.Value & ", Ship_code = '" & txtShipCode.Text & "', IndicativePricing = " & chkIndicativePricing.Value _
                & ", IndicativePricingMin = " & Val(txtContractMin.Text) & ", IndicativePricingMax = " & Val(txtContractMax.Text) & ", ExcludeWeeklyCostUpdate = " & chkExcludeFromCostUpdate.Value & ", PrintClubLevel = " & chkPrintClubLevel.Value & " WHERE contract_id = " & Me.Tag
                ' APP-4484 End, APP-4595 End, APP-5002, App-4215 End
            End If
            ' end
            'Ensure all affected packages have the same contract currency code
            txtSQL$ = txtSQL$ & "; UPDATE dbo.package_detail_supplier " & _
                                " SET package_detail_supplier.currency_code = cnt.currency_code " & _
                                " FROM dbo.package_detail_supplier pds " & _
                                " INNER JOIN dbo.contract cnt ON pds.contract_id = cnt.contract_id " & _
                                " WHERE pds.contract_id = " & Me.Tag & _
                                " AND pds.supplier_id > 0 " & _
                                " AND pds.currency_code <> '' " & _
                                " AND pds.currency_code <> cnt.currency_code"
        Else
            cnct = GetId("CONTRACT")
            If cnct > 0 Then
                Me.Tag = cnct
                ' dc-mod APP-1741
                If chkCmbo.Value = 1 Then
                    txtSQL$ = "INSERT INTO contract(contract_id, supplier_code, description, start_date, end_date, combination, creator_id, create_date, currency_code, min_comb, status1, country_id, city_id, office_id, department_id, contract_comments, hide_itin, supplier_contact, pax_weight, Print_Passport_details, PrintOPRefNo, PrintFlightDetails, PrintSabrePNR, " & _
                    " PrintPenSenCardNo, PrintContactInfo, Ship_Code, IndicativePricing, IndicativePricingMin, IndicativePricingMax, ExcludeWeeklyCostUpdate, PrintClubLevel) VALUES (" & cnct & ", " & cmbType.ItemData(cmbType.ListIndex) & ", '" & FixQuote(txtItem(0).Text) & "', '" & Format(dtItem(0).Value, gDateFmt) & "', '" & Format(dtItem(1).Value, gDateFmt) & "', " & chkCmbo.Value & ", '" & FixQuote(Trim$(cmbUsr.Text)) & "', '" & txtItem(7).Text & "', '" & Left$(cmbCur.Text, InStr(cmbCur.Text, "-") - 1) & _
                    "', " & txtItem(4).Text & ", '" & btnsel(0).Tag & "', " & cmbCtry.ItemData(cmbCtry.ListIndex) & ", " & cmbCity.ItemData(cmbCity.ListIndex) & "," & Office & "," & dept & ", '" & FixQuote(Trim(txtItem(3).Text)) & "', '" & chkItin.Value & "', " & cmbSupplierContact.ItemData(cmbSupplierContact.ListIndex) & _
                        ", " & chkPaxWeight.Value & ", " & chkPrintPassportDetails.Value & ", " & chkPrintOPRefNo & ", " & chkPrintFlightDetails & ", " & chkPrintSabrePNR & ", " & chkPrintPenSenCardNo & ", " & chkPrintContactInfo & ",'" & txtShipCode.Text & "', " & chkIndicativePricing & ", " & Val(txtContractMin.Text) & ", " & Val(txtContractMax.Text) & ", " & chkExcludeFromCostUpdate.Value & ", " & chkPrintClubLevel.Value & " )"
                Else
                    txtSQL$ = "INSERT INTO contract(contract_id, supplier_code, description, start_date, end_date, combination, creator_id, create_date, currency_code, status1, country_id, city_id, office_id, department_id, contract_comments, hide_itin, supplier_contact, pax_weight, Print_Passport_details, PrintOPRefNo, PrintFlightDetails, PrintSabrePNR, " & _
                    " PrintPenSenCardNo, PrintContactInfo, Ship_Code, IndicativePricing, IndicativePricingMin, IndicativePricingMax, ExcludeWeeklyCostUpdate, PrintClubLevel) VALUES (" & cnct & ", " & cmbType.ItemData(cmbType.ListIndex) & ", '" & FixQuote(txtItem(0).Text) & "', '" & Format(dtItem(0).Value, gDateFmt) & "', '" & Format(dtItem(1).Value, gDateFmt) & "', " & chkCmbo.Value & ", '" & FixQuote(Trim$(cmbUsr.Text)) & "', '" & txtItem(7).Text & "', '" & Left$(cmbCur.Text, InStr(cmbCur.Text, "-") - 1) & _
                    "', '" & btnsel(0).Tag & "', " & cmbCtry.ItemData(cmbCtry.ListIndex) & ", " & cmbCity.ItemData(cmbCity.ListIndex) & "," & Office & "," & dept & ", '" & FixQuote(Trim(txtItem(3).Text)) & "', '" & chkItin.Value & "', " & cmbSupplierContact.ItemData(cmbSupplierContact.ListIndex) & ", " & _
                         chkPaxWeight.Value & ", " & chkPrintPassportDetails.Value & ", " & chkPrintOPRefNo & ", " & chkPrintFlightDetails & ", " & chkPrintSabrePNR & ", " & chkPrintPenSenCardNo & ", " & chkPrintContactInfo & ",'" & txtShipCode.Text & "', " & chkIndicativePricing & ", " & Val(txtContractMin.Text) & ", " & Val(txtContractMax.Text) & ", " & chkExcludeFromCostUpdate.Value & ", " & chkPrintClubLevel.Value & " )"
                End If
                ' end
            End If
        End If
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            Exit Sub
        End If
        Call MsgBox("Your data has been successfully saved.", vbExclamation, GetAppTitle)
        gCHANGE = True
        Me.Hide
        
    Case 1:     'Save As
        If MsgBox("This will save all contract information to a new contract.  Do you wish to Continue ?", vbYesNoCancel, GetAppTitle) <> vbYes Then
            Exit Sub
        End If
        With cib
            .BoxCaption = "Save Contract As"
            .BoxPromptText = "Enter a New Contract Name:"
            .BoxDataType = ibxText
            .TextLengthMax = 150
            .ShowDataTypeDescription = False
            .InputBoxValue "", cntName$, m
        End With
        If m = vbCancel Then Exit Sub
        cntName$ = FixQuote(cntName$)
        
        resp = MsgBox("Do you want to change Suppliers ?", vbYesNoCancel, GetAppTitle)
        If resp = vbYes Then    'Yes
            gCHANGE = False
            LoadVBForm frmFindRefSel
            frmFindRefSel!optRef(0).enabled = False
            frmFindRefSel!optRef(1).Value = True
            frmFindRefSel.Show vbModal
            If gCHANGE Then
                If frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.row) > 0 Then
                    sup = Str(frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.row))
                    Unload frmFindRefSel
                    Set frmFindRefSel = Nothing
                Else
                    Unload frmFindRefSel
                    Set frmFindRefSel = Nothing
                    Exit Sub
                End If
            Else
                sup = "supplier_id"
            End If
        ElseIf resp = vbNo Then 'No
            sup = "supplier_id"
        Else    'Cancel
            Exit Sub
        End If
        
        resp = MsgBox("Do you want to change the Allotment Code ?", vbYesNoCancel, GetAppTitle)
        If resp = vbYes Then
        
            'Display the last allotment code
            txtSQL = "select top 1 isnull(pool_code, '') as pool_code from dbo.contract_detail where contract_id = " & Me.Tag & " order by start_date desc"
            If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
                load frmAddPoolCode
                frmAddPoolCode.txtAllotmentSource(0).Text = Trim(RECSET(0)("pool_code"))
            End If

            frmAddPoolCode.Show vbModal
            
            If frmAddPoolCode.opt(0).Value = True Then
                allt$ = "'" & Trim(UCase(frmAddPoolCode.txtAllotment.Text)) & "'"
            ElseIf frmAddPoolCode.opt(1).Value = True Then
                allt$ = "'FREESALE'"
            ElseIf frmAddPoolCode.opt(2).Value = True Then
                allt$ = "'ONREQUEST'"
            ElseIf frmAddPoolCode.opt(3).Value = True Then
                With frmAddPoolCode
                    For i = 0 To .txtAllotmentDest.count - 1
                        If Trim(.txtAllotmentSource(i).Text) <> "" Then
                            If allt$ = "" Then
                                allt$ = "REPLACE(pool_code, '" & Trim(UCase(.txtAllotmentSource(i).Text)) & "','" & Trim(UCase(.txtAllotmentDest(i).Text)) & "')"
                            Else
                                allt$ = "REPLACE(" & UCase(allt$) & ", '" & Trim(UCase(.txtAllotmentSource(i).Text)) & "','" & Trim(UCase(.txtAllotmentDest(i).Text)) & "')"
                            End If
                        End If
                    Next
                End With
            ElseIf frmAddPoolCode.opt(4).Value = True Then
                allt$ = "case when pool_code like '" & Trim(UCase(frmAddPoolCode.txtAllotmentChars1.Text)) & "%' then pool_code + '" & UCase(frmAddPoolCode.txtAllotmentChars2.Text) & "' Else pool_code End"
            Else
                allt$ = "'FREESALE'"
            End If
            Unload frmAddPoolCode
        ElseIf resp = vbNo Then 'No
            allt$ = "pool_code"
        Else    'Cancel
            Exit Sub
        End If
        
        resp = MsgBox("Would you like to copy the Pricing Components into the new contract?", vbYesNoCancel, GetAppTitle)
        Select Case resp
        Case vbYes:
            copyPricing = True
        Case vbNo:
            copyPricing = False
        Case vbCancel:
            Exit Sub
        End Select
                
        cnct = GetId("CONTRACT")
        gDB.BeginTrans
        ' APP-4484 Start, APP-4595 Start, APP-5002 Start
        ' Save As
        txtSQL$ = "INSERT INTO dbo.contract (contract_id, supplier_code, description, start_date, end_date, combination, creator_id, create_date, currency_code, min_comb, status1, country_id, city_id, office_id, department_id, contract_comments, hide_itin, supplier_contact, Ship_code, IndicativePricing,IndicativePricingMin, IndicativePricingMax, ExcludeWeeklyCostUpdate, PrintClubLevel) SELECT " & cnct & ", supplier_code, '" & cntName$ & "', start_date, end_date, combination, '" & FixQuote(gUSRID) & "', '" & Format(Now, gDateFmt) & "', currency_code, min_comb, status1, country_id, city_id, " & cmbOffice.ItemData(cmbOffice.ListIndex) & ", " & cmbDept.ItemData(cmbDept.ListIndex) & ", contract_comments, hide_itin, 0, Ship_Code, IndicativePricing,"
        txtSQL$ = txtSQL$ & " IndicativePricingMin, IndicativePricingMax, 0, PrintClubLevel FROM dbo.contract WHERE contract_id = " & Me.Tag
        ' APP-4484 End, APP-4595 end, APP-5002 end
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            gDB.RollbackTrans
            Exit Sub
        End If
        
        txtSQL$ = "INSERT INTO dbo.contract_detail (contract_id, supplier_id, guest_config_id, room_type_id, code1, start_date, end_date, price_desc, min_config, max_config, actual_flag, required, cost, price_quantity, wkend_def, wkend_cost, consecutive, free_code, pool_code, comments, season_no, voucher, max_child_age, days_of_week, rate_type, comments2, tax, GST_net, wkend_tax, wkend_GST, share_type) SELECT " & cnct & ", " & sup$ & ", guest_config_id, room_type_id, code1, start_date, end_date, price_desc, min_config, max_config, actual_flag, required, cost, price_quantity, wkend_def, wkend_cost, consecutive, free_code, " & allt$ & ", comments, season_no, voucher, max_child_age, days_of_week, rate_type, REPLACE(comments2, '" & FixQuote(txtItem(0).Text) & "', '" & FixQuote(cntName$) & "'), tax, GST_net, wkend_tax, wkend_GST, share_type FROM contract_detail WHERE contract_id = " & Me.Tag
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            gDB.RollbackTrans
            Exit Sub
        End If
        
        If copyPricing = True Then
            txtSQL$ = "INSERT INTO dbo.contract_price (contract_id, supplier_id, guest_config_id, room_type_id, code1, start_date, end_date, min_config, price_desc, sale_code, sale_curr, price, non_commission, gst, wkend_price, wkend_non_comm, wkend_GST, extend_price, extend_gst, markup, min_comm, max_comm, exchange) SELECT " & cnct & ", " & sup$ & ", guest_config_id, room_type_id, code1, start_date, end_date, min_config, price_desc, sale_code, sale_curr, price, non_commission, gst, wkend_price, wkend_non_comm, wkend_GST, extend_price, extend_gst, markup, min_comm, max_comm, exchange FROM contract_price WHERE contract_id = " & Me.Tag
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
        End If
        
        gDB.CommitTrans
        Call MsgBox("Your data has been successfully saved.", vbExclamation, GetAppTitle)
        Me.Tag = cnct
        txtItem(0).Text = cntName$
        gSAVEAS = True
        gCHANGE = True
        Me.Hide
    Case 3:     'Close
        Unload Me
        
    End Select
    
End Sub

Private Sub Form_Activate()
Dim txtSQL$
    
    bFlag = False
    If gMODIFY Then
        cmbStatus.enabled = True
        ' dc-mod APP-1741
        ' APP-4484 Start
        txtSQL$ = "SELECT supplier_code, description, start_date, end_date, combination, currency_code, min_comb, creator_id, create_date, status1, country_id, country_name, city_id, city_name, office_id, office_name, department_id, department_name, contract_comments, hide_itin, supplier_contact, isnull(pax_weight,0) as pax_weight, isnull(print_passport_details,0) as print_passport_details, isnull(PrintOPRefNo,0) as PrintOPRefNo, isnull(PrintFlightDetails,0) as PrintFlightDetails, isnull(PrintSabrePNR,0) as PrintSabrePNR, isnull(PrintPenSenCardNo,0) as PrintPenSenCardNo, isnull(PrintContactInfo,0) as PrintContactInfo, Ship_Code, isnull(IndicativePricing,0) as IndicativePricing, isnull(IndicativePricingMin,0) as IndicativePricingMin, isnull(IndicativePricingMax,0) as IndicativePricingMax, ExcludeWeeklyCostUpdate, PrintClubLevel FROM dbo.contract_view WHERE contract_id = " & Me.Tag
        ' end
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Call ChooseItem(cmbType, RECSET(0)("supplier_code"))
            
            chkItin.Visible = False
            chkPrintPassportDetails.Visible = True
            chkPaxWeight.Visible = False
            chkPrintOPRefNo.Visible = False
            chkPrintFlightDetails.Visible = False
            chkPrintSabrePNR.Visible = False
            chkPrintPenSenCardNo.Visible = False
            ' dc-mod APP-1741
            chkPrintContactInfo.Visible = False
            ' end
            chkPrintClubLevel.Visible = False ' APP-4215
            Select Case RECSET(0)("supplier_code")
                Case 2
                    chkPrintSabrePNR.Visible = True
                    chkPrintOPRefNo.Visible = True
                    ' dc-mod APP-1741
                    chkPaxWeight.Visible = True
                    chkPrintContactInfo.Visible = True
                    ' end
                Case 5
                    chkPaxWeight.Visible = True
                    chkPrintOPRefNo.Visible = True
                ' APP-4215 Start
                Case 8, 10, 12
                    chkPrintFlightDetails.Visible = True
                    chkPrintPenSenCardNo.Visible = True
                    chkItin.Visible = True
                Case 1
                    chkPrintFlightDetails.Visible = True
                    chkPrintPenSenCardNo.Visible = True
                    chkItin.Visible = True
                    chkPrintClubLevel.Visible = True
                ' APP-4215 End
            End Select

            txtItem(0).Text = "" & RECSET(0)("description")
            dtItem(0).Value = Format(RECSET(0)("start_date"), gDateFmt)
            dtItem(1).Value = Format(RECSET(0)("end_date"), gDateFmt)
            chkCmbo.Value = RECSET(0)("combination")
            chkItin.Value = RECSET(0)("hide_itin")
            chkPaxWeight.Value = RECSET(0)("pax_weight")
            chkPrintPassportDetails.Value = RECSET(0)("print_passport_details")
            chkPrintOPRefNo.Value = RECSET(0)("PrintOPRefNo")
            chkPrintFlightDetails.Value = RECSET(0)("PrintFlightDetails")
            chkPrintSabrePNR.Value = RECSET(0)("PrintSabrePNR")
            chkPrintPenSenCardNo.Value = RECSET(0)("PrintPenSenCardNo")
            ' dc-mod APP-1741
            chkPrintContactInfo.Value = RECSET(0)("PrintContactInfo")
            ' end
            ' dc-mod APP-4215
            chkPrintClubLevel.Value = IIf(RECSET(0)("PrintClubLevel") = True, 1, 0)
            ' end
            chkIndicativePricing.Value = RECSET(0)("IndicativePricing") ' APP-4484
            txtContractMin.Text = RECSET(0)("IndicativePricingMin") ' APP-4595
            txtContractMax.Text = RECSET(0)("IndicativePricingMax") ' APP-4595
            chkExcludeFromCostUpdate.Value = IIf(RECSET(0)("ExcludeWeeklyCostUpdate") = True, 1, 0) ' APP-5002
            Call ChooseItem(cmbSupplierContact, RECSET(0)("supplier_contact"))

            Select Case RECSET(0)("status1")
            Case "L":
                cmbStatus.ListIndex = 0
                btnsel(0).Tag = "L"
            Case "P":
                cmbStatus.ListIndex = 1
                btnsel(0).Tag = "P"
            Case "S":
                cmbStatus.ListIndex = 2
                btnsel(0).Tag = "S"
            Case "I":
                cmbStatus.ListIndex = 3
                btnsel(0).Tag = "I"
            Case "C":
                cmbStatus.ListIndex = 4
                btnsel(0).Tag = "C"
            Case Else:
                cmbStatus.ListIndex = 0
                btnsel(0).Tag = "L"
            End Select
            
            'Store the original status
            orig_status = btnsel(0).Tag
            
            Call ChooseText_wDash(cmbCur, RECSET(0)("currency_code"))
            txtItem(4).Text = Format(RECSET(0)("min_comb"), "0")
            txtItem(7).Text = Format(RECSET(0)("create_date"), gDateFmt)
            txtItem(3).Text = RECSET(0)("contract_comments")
            If Not vb6IsNull(RECSET(0)("creator_id")) And RECSET(0)("creator_id") <> "" Then
                cmbUsr.AddItem RECSET(0)("creator_id")
                cmbUsr.ListIndex = 0
                cmbUsr.Tag = Format(RECSET(0)("creator_id"))
            End If
            If Not vb6IsNull(RECSET(0)("country_id")) And RECSET(0)("country_id") <> 0 Then
                cmbCtry.AddItem RECSET(0)("country_name")
                cmbCtry.ItemData(cmbCtry.NewIndex) = RECSET(0)("country_id")
                cmbCtry.ListIndex = cmbCtry.NewIndex
            Else
                cmbCtry.AddItem "[None]"
                cmbCtry.ItemData(cmbCtry.NewIndex) = 0
                cmbCtry.ListIndex = cmbCtry.NewIndex
            End If
            If Not vb6IsNull(RECSET(0)("city_id")) And RECSET(0)("city_id") <> 0 Then
                cmbCity.AddItem RECSET(0)("city_name")
                cmbCity.ItemData(cmbCity.NewIndex) = RECSET(0)("city_id")
                cmbCity.ListIndex = cmbCity.NewIndex
            Else
                cmbCity.AddItem "[None]"
                cmbCity.ItemData(cmbCity.NewIndex) = 0
                cmbCity.ListIndex = cmbCity.NewIndex
            End If
            If Not vb6IsNull(RECSET(0)("office_id")) And RECSET(0)("office_id") <> 0 Then
                cmbOffice.AddItem RECSET(0)("office_name")
                cmbOffice.ItemData(cmbOffice.NewIndex) = RECSET(0)("office_id")
                cmbOffice.ListIndex = cmbOffice.NewIndex
            Else
                cmbOffice.AddItem "[None]"
                cmbOffice.ItemData(cmbOffice.NewIndex) = 0
                cmbOffice.ListIndex = cmbOffice.NewIndex
            End If
            If Not vb6IsNull(RECSET(0)("department_id")) And RECSET(0)("department_id") <> 0 Then
                cmbDept.AddItem RECSET(0)("department_name")
                cmbDept.ItemData(cmbDept.NewIndex) = RECSET(0)("department_id")
                cmbDept.ListIndex = cmbDept.NewIndex
            Else
                cmbDept.AddItem "[None]"
                cmbDept.ItemData(cmbDept.NewIndex) = 0
                cmbDept.ListIndex = cmbDept.NewIndex
            End If
            ' APP-3242
            If RECSET(0)("supplier_code") = 10 Then
                lblShipCode.enabled = True
                txtShipCode.enabled = True
                txtShipCode.Text = RECSET(0)("Ship_Code")
            Else
                lblShipCode.enabled = False
                txtShipCode.enabled = False
            End If
            
        End If
        flemnu(1).enabled = True
    Else
        cmbUsr.AddItem gUSRID
        cmbUsr.ListIndex = 0
        cmbUsr.Tag = gUSRID
        cmbStatus.enabled = False
        cmbStatus.ListIndex = 0
        Call ChooseText_wDash(cmbCur, gCurr)
        txtItem(7).Text = Format(Now, gDateFmt)
        txtItem(3).Text = ""
        flemnu(1).enabled = False
    End If
    
    Loading = False
    
End Sub

Private Sub Form_Load()
Dim i As Integer
Dim txtSQL$
    
    Loading = True
    
    cmbOfficeLoad = False
    cmbDeptLoad = False
    
    txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'CONTRACT TYPE' AND id NOT IN (0, 3, 6, 9, 11) ORDER BY description"
    txtSQL$ = txtSQL$ & "; SELECT DISTINCT 0, currency_code + ' - ' + description FROM curr WHERE currency_type = 2 ORDER BY currency_code + ' - ' + description"     '2 = Product Currency
    
    chkPrintPassportDetails.Visible = True
    chkPaxWeight.Visible = False
    chkPrintOPRefNo.Visible = False
    chkPrintFlightDetails.Visible = False
    chkPrintSabrePNR.Visible = False
    chkPrintPenSenCardNo.Visible = False
    chkItin.Visible = False
    chkIndicativePricing.enabled = False ' APP-4484
    lblShipCode.enabled = False
    txtShipCode.enabled = False
    ' dc-mod APP-1741
    chkPrintContactInfo.Visible = False
    ' end
    chkPrintClubLevel.Visible = False ' APP-4215
    If cmbType.ListIndex <> -1 Then
        Select Case cmbType.ItemData(cmbType.ListIndex)
            Case 2
                chkPrintSabrePNR.Visible = True
                chkPrintOPRefNo.Visible = True
                ' dc-mod APP-1741
                chkPaxWeight.Visible = True
                chkPrintContactInfo.Visible = True
                ' end
            Case 5
                chkPaxWeight.Visible = True
                chkPrintOPRefNo.Visible = True
            ' APP-4215 Start
            Case 8, 12
                chkPrintFlightDetails.Visible = True
                chkPrintPenSenCardNo.Visible = True
                chkItin.Visible = True
            Case 10
                chkPrintFlightDetails.Visible = True
                chkPrintPenSenCardNo.Visible = True
                chkItin.Visible = True
                lblShipCode.enabled = True
                txtShipCode.enabled = True
            Case 1
                chkPrintFlightDetails.Visible = True
                chkPrintPenSenCardNo.Visible = True
                chkItin.Visible = True
                chkPrintClubLevel.Visible = True
            ' APP-4215 End
        End Select
    End If
    
    Call LoadBox(cmbType, txtSQL$, 0)
    If cmbType.ItemData(cmbType.ListIndex) = 1 Or cmbType.ItemData(cmbType.ListIndex) = 10 Then
        chkItin.Visible = True
    Else
        chkItin.Visible = False
    End If
    
    
    ' APP-4594 Start
    If cmbType.ItemData(cmbType.ListIndex) = 5 Then
        fraContractValueRanges.enabled = True
        txtContractMin.enabled = True
        txtContractMax.enabled = True
        txtContractMax.enabled = True
        txtContractMin.enabled = True
        labMin.enabled = True
        labMax.enabled = True
    Else
        fraContractValueRanges.enabled = False
        txtContractMin.enabled = False
        txtContractMax.enabled = False
        txtContractMin.enabled = False
        txtContractMax.enabled = False
        labMin.enabled = False
        labMax.enabled = False
        txtContractMin.Text = 0
        txtContractMax.Text = 0
    End If
    ' APP-4594 End
    
    Call LoadBox2(cmbCur, RECSET(4).NextRecordset, 0)
    
    txtSQL$ = "SELECT id, description FROM dbo.lookup WHERE type = 'SUPPLIER CONTACT TYPE' and id > 0 ORDER BY id"
    Call LoadBox_wText(cmbSupplierContact, txtSQL$, 0, "[None]")
    
    cmbStatus.AddItem "Loading"             'L
    cmbStatus.AddItem "Pending"             'P
    cmbStatus.AddItem "On Sale"             'S
    cmbStatus.AddItem "Internal Sale Only"  'I
    cmbStatus.AddItem "Closed"              'C
    
    For i = 0 To 1
        dtItem(i).Format = dtpCustom
        dtItem(i).CustomFormat = gDateFmt
        dtItem(i).Value = Now
    Next i
    dtItem(1).Value = "31 Mar 2050"
    
    flemnu(0).enabled = False
    btnsel(0).enabled = False
    txtItem(4).enabled = False
    
    gSAVEAS = False
    
    Loading = False
    
End Sub

Private Sub txtContractMax_KeyPress(KeyAscii As Integer)
' APP-4595 Start
    If KeyAscii = 8 Or KeyAscii = 127 Then
        Exit Sub
    Else
        If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
    End If
End Sub

Private Sub txtContractMin_KeyPress(KeyAscii As Integer)

    If KeyAscii = 8 Or KeyAscii = 127 Then
        Exit Sub
    Else
        If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
    End If
' APP-4595 End
End Sub



Private Sub txtitem_Change(Index As Integer)
    
    If Loading Then Exit Sub
    bFlag = True
    btnsel(0).enabled = True
    flemnu(0).enabled = True
    
End Sub

Private Sub txtItem_GotFocus(Index As Integer)

    'select text on focus
    txtItem(Index).SelStart = 0
    txtItem(Index).SelLength = Len(txtItem(Index))
    
End Sub

Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)

    Select Case Index
    Case 6, 7:
        KeyAscii = 0
    End Select
    
End Sub

