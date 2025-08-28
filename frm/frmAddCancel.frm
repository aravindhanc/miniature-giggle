VERSION 5.00
Begin VB.Form frmAddCancel 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cancellations/Deposit/Final Payment Rules"
   ClientHeight    =   6240
   ClientLeft      =   2865
   ClientTop       =   1575
   ClientWidth     =   6555
   Icon            =   "frmAddCancel.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6240
   ScaleWidth      =   6555
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fme 
      Caption         =   "This Rule Applies to a:"
      Height          =   615
      Index           =   2
      Left            =   960
      TabIndex        =   36
      Top             =   120
      Width           =   3975
      Begin VB.OptionButton opt 
         Caption         =   "Package(s)"
         CausesValidation=   0   'False
         Height          =   255
         Index           =   0
         Left            =   600
         TabIndex        =   38
         Top             =   240
         Width           =   1215
      End
      Begin VB.OptionButton opt 
         Caption         =   "Contract(s)"
         CausesValidation=   0   'False
         Height          =   255
         Index           =   1
         Left            =   2280
         TabIndex        =   37
         Top             =   240
         Width           =   1215
      End
   End
   Begin VB.Frame fme 
      Caption         =   "Contract Details"
      ClipControls    =   0   'False
      Height          =   975
      Index           =   1
      Left            =   120
      TabIndex        =   26
      Top             =   3600
      Width           =   6255
      Begin VB.ComboBox cmbContractType 
         Height          =   315
         ItemData        =   "frmAddCancel.frx":000C
         Left            =   1800
         List            =   "frmAddCancel.frx":000E
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   240
         Width           =   3495
      End
      Begin VB.CommandButton cmdFind 
         Caption         =   "..."
         Height          =   255
         Index           =   1
         Left            =   5400
         TabIndex        =   8
         Top             =   600
         Width           =   495
      End
      Begin VB.Label lbl 
         Caption         =   "Contract Type:"
         Height          =   255
         Index           =   7
         Left            =   480
         TabIndex        =   35
         Top             =   300
         Width           =   1095
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Contract:"
         Height          =   255
         Index           =   8
         Left            =   720
         TabIndex        =   34
         Top             =   600
         Width           =   855
      End
      Begin VB.Label lblContract 
         BorderStyle     =   1  'Fixed Single
         Height          =   255
         Left            =   1800
         TabIndex        =   33
         Top             =   600
         Width           =   3495
      End
   End
   Begin VB.Frame fme 
      Caption         =   "Package Details"
      ClipControls    =   0   'False
      Height          =   2055
      Index           =   0
      Left            =   120
      TabIndex        =   25
      Top             =   1560
      Width           =   6255
      Begin VB.ComboBox cmbTourClassification 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         ItemData        =   "frmAddCancel.frx":0010
         Left            =   1800
         List            =   "frmAddCancel.frx":0012
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   1320
         Width           =   3495
      End
      Begin VB.ComboBox cmbBrand 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         ItemData        =   "frmAddCancel.frx":0014
         Left            =   1800
         List            =   "frmAddCancel.frx":0016
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   240
         Width           =   3495
      End
      Begin VB.ComboBox cmbTourMarket 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         ItemData        =   "frmAddCancel.frx":0018
         Left            =   1800
         List            =   "frmAddCancel.frx":001A
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   960
         Width           =   3495
      End
      Begin VB.ComboBox cmbPackageType 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         ItemData        =   "frmAddCancel.frx":001C
         Left            =   1800
         List            =   "frmAddCancel.frx":001E
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   600
         Width           =   3495
      End
      Begin VB.CommandButton cmdFind 
         Caption         =   "..."
         Height          =   255
         Index           =   0
         Left            =   5400
         TabIndex        =   6
         Top             =   1680
         Width           =   495
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Tour Classification:"
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   32
         Top             =   1380
         Width           =   1455
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Brand:"
         Height          =   255
         Index           =   2
         Left            =   960
         TabIndex        =   31
         Top             =   300
         Width           =   615
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Tour Market:"
         Height          =   255
         Index           =   4
         Left            =   480
         TabIndex        =   30
         Top             =   1020
         Width           =   1095
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Package Type:"
         Height          =   255
         Index           =   3
         Left            =   360
         TabIndex        =   29
         Top             =   660
         Width           =   1215
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Package:"
         Height          =   255
         Index           =   6
         Left            =   720
         TabIndex        =   28
         Top             =   1680
         Width           =   855
      End
      Begin VB.Label lblPackage 
         BorderStyle     =   1  'Fixed Single
         Height          =   255
         Left            =   1800
         TabIndex        =   27
         Top             =   1680
         Width           =   3495
      End
   End
   Begin VB.ComboBox cmbApplication 
      Height          =   315
      Left            =   1920
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   840
      Width           =   2895
   End
   Begin VB.TextBox txtItem 
      Height          =   255
      Index           =   2
      Left            =   2400
      MaxLength       =   10
      TabIndex        =   12
      Text            =   "0"
      Top             =   5400
      Width           =   1335
   End
   Begin VB.TextBox txtItem 
      Height          =   255
      Index           =   1
      Left            =   3720
      TabIndex        =   10
      Text            =   "0"
      Top             =   4680
      Width           =   615
   End
   Begin VB.ComboBox cmbCompany 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      ItemData        =   "frmAddCancel.frx":0020
      Left            =   1920
      List            =   "frmAddCancel.frx":0022
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   1200
      Width           =   3495
   End
   Begin VB.CommandButton btnSel 
      Caption         =   "&Cancel"
      Height          =   375
      Index           =   2
      Left            =   5280
      TabIndex        =   15
      Top             =   5760
      Width           =   1095
   End
   Begin VB.CommandButton btnSel 
      Caption         =   "&Save"
      Height          =   375
      Index           =   0
      Left            =   5280
      TabIndex        =   14
      Top             =   5280
      Width           =   1095
   End
   Begin VB.ComboBox cmbItemType 
      Height          =   315
      Left            =   1920
      Style           =   2  'Dropdown List
      TabIndex        =   13
      Top             =   5760
      Width           =   2295
   End
   Begin VB.TextBox txtItem 
      Height          =   255
      Index           =   0
      Left            =   1920
      TabIndex        =   9
      Text            =   "0"
      Top             =   4680
      Width           =   615
   End
   Begin VB.ComboBox cmbAction 
      Height          =   315
      Left            =   1920
      Style           =   2  'Dropdown List
      TabIndex        =   11
      Top             =   5040
      Width           =   3135
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Item Type:"
      Height          =   255
      Index           =   13
      Left            =   840
      TabIndex        =   24
      Top             =   5820
      Width           =   855
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Min Days:"
      Height          =   255
      Index           =   9
      Left            =   960
      TabIndex        =   23
      Top             =   4680
      Width           =   735
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Amount/Rate:"
      Height          =   255
      Index           =   12
      Left            =   600
      TabIndex        =   22
      Top             =   5400
      Width           =   1095
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Caption         =   "Cancellation Action:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   11
      Left            =   240
      TabIndex        =   21
      Top             =   5070
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Caption         =   "Max Days:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   10
      Left            =   2760
      TabIndex        =   20
      Top             =   4680
      Width           =   855
   End
   Begin VB.Label lbl 
      Caption         =   "$"
      ForeColor       =   &H000000FF&
      Height          =   255
      Index           =   15
      Left            =   2160
      TabIndex        =   19
      Top             =   5400
      Width           =   255
   End
   Begin VB.Label lbl 
      Caption         =   "%"
      ForeColor       =   &H000000FF&
      Height          =   255
      Index           =   16
      Left            =   3840
      TabIndex        =   18
      Top             =   5400
      Width           =   255
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Company:"
      Height          =   255
      Index           =   1
      Left            =   960
      TabIndex        =   17
      Top             =   1260
      Width           =   735
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Rule Type:"
      Height          =   255
      Index           =   0
      Left            =   840
      TabIndex        =   16
      Top             =   900
      Width           =   855
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      Index           =   2
      X1              =   0
      X2              =   7440
      Y1              =   15
      Y2              =   15
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      Index           =   3
      X1              =   0
      X2              =   7440
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Save"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Cancel"
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmAddCancel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Integer

Private Sub btnsel_Click(Index As Integer)
    Call flemnu_Click(Index)
End Sub
Private Sub cmbAction_Click()
    If Loading Then Exit Sub
    Select Case cmbAction.ListIndex
    Case 0:     'Blank
        lbl(15).Visible = False
        lbl(16).Visible = False
    Case 1, 3:     '$Rate or Average
        lbl(15).Visible = True
        lbl(16).Visible = False
    Case 2, 4:     '%Percentage or %Percentage of Deposit
        lbl(15).Visible = False
        lbl(16).Visible = True
    End Select
    btnSel(0).enabled = True
    flemnu(0).enabled = True
End Sub
Private Sub cmbApplication_Click()
    If Loading Then Exit Sub
    btnSel(0).enabled = True
    flemnu(0).enabled = True
    Select Case cmbApplication.ListIndex
    Case 0:
        lbl(11).Caption = "Cancellation Action"
        lbl(10).Visible = True
        txtItem(1).Visible = True
    Case 1:
        lbl(11).Caption = "Deposit Action"
        lbl(10).Visible = False
        txtItem(1).Visible = False
        txtItem(1).Text = "0"
    Case 2:
        lbl(11).Caption = "Final Pay Action"
        lbl(10).Visible = False
        txtItem(1).Visible = False
        txtItem(1).Text = "0"
    End Select
End Sub
Private Sub cmbBrand_Click()
    If Loading Then Exit Sub
    btnSel(0).enabled = True
    flemnu(0).enabled = True
End Sub
Private Sub cmbCompany_Click()
    If Loading Then Exit Sub
    btnSel(0).enabled = True
    flemnu(0).enabled = True
End Sub
Private Sub cmbItemType_Click()
    If Loading Then Exit Sub
    btnSel(0).enabled = True
    flemnu(0).enabled = True
End Sub
Private Sub cmbTourClassification_Click()
    If Loading Then Exit Sub
    btnSel(0).enabled = True
    flemnu(0).enabled = True
End Sub
Private Sub cmbTourMarket_Click()
    If Loading Then Exit Sub
    btnSel(0).enabled = True
    flemnu(0).enabled = True
End Sub
Private Sub cmbPackageType_Click()
    If Loading Then Exit Sub
    btnSel(0).enabled = True
    flemnu(0).enabled = True
End Sub
Private Sub cmbContractType_Click()
    If Loading Then Exit Sub
    btnSel(0).enabled = True
    flemnu(0).enabled = True
End Sub
Private Sub cmdFind_Click(Index As Integer)
    Select Case Index
    Case 0:     'Find a Package
        gCHANGE = False
        'zzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzz
        'frmfindpackage.Show vbModal
        If gCHANGE Then
            'lblPackage.Tag = frmfindpackage.Tag
            'lblPackage.Caption = Trim$(frmfindpackage.lstPckg.text)
            'Unload frmfindpackage
            'Set frmfindpackage = Nothing
            btnSel(0).enabled = True
            flemnu(0).enabled = True
        End If
    Case 1:     'Find a Contract
        gCHANGEITEM = False
        frmAddLay2.Show vbModal
        If gCHANGEITEM Then
            lblContract.Tag = frmAddLay2.grdCnt.RowData(frmAddLay2.grdCnt.row)
            lblContract.Caption = frmAddLay2.grdCnt.TextMatrix(frmAddLay2.grdCnt.row, 2)
            Unload frmAddLay2
            Set frmAddLay2 = Nothing
            btnSel(0).enabled = True
            flemnu(0).enabled = True
        End If
    End Select
End Sub
Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$
Dim i           As Integer
Dim txtType$
Dim application As String
Dim amountRate  As Double

    Select Case Index
    Case 0:     'save
        
        'Validate company
        If cmbCompany.ListIndex <= 0 Then
            Call MsgBox("Company must be selected", vbExclamation, GetAppTitle)
            cmbCompany.SetFocus
            Exit Sub
        End If
        
        'Rule is for a package
        If opt(0).Value = True Then
            If cmbBrand.ListIndex <= 0 And cmbPackageType.ListIndex <= 0 And cmbTourMarket.ListIndex <= 0 And cmbTourClassification.ListIndex <= 0 And Val(lblPackage.Tag) = 0 Then
                Call MsgBox("At least one Package Detail must be selected.", vbExclamation, GetAppTitle)
                cmbBrand.SetFocus
                Exit Sub
            End If
        Else    'Rule is for a contract
            If cmbContractType.ListIndex <= 0 And Val(lblContract.Tag) = 0 Then
                Call MsgBox("At least one Contract Detail must be selected.", vbExclamation, GetAppTitle)
                cmbContractType.SetFocus
                Exit Sub
            End If
        End If
        
        'Validate Cancellation Rules
        If cmbApplication.ListIndex = 0 Then
            'Action must be selected
            If cmbAction.ListIndex = 0 Then
                Call MsgBox("Action must be selected.", vbExclamation, GetAppTitle)
                cmbAction.SetFocus
                Exit Sub
            End If
            'Item Type must be selected
            If cmbAction.ListIndex > 0 And cmbAction.ListIndex < 4 Then
                If cmbItemType.ListIndex = 0 Then
                    Call MsgBox("Item Type must be selected.", vbExclamation, GetAppTitle)
                    cmbItemType.SetFocus
                    Exit Sub
                End If
                If cmbAction.ListIndex = 2 Or cmbAction.ListIndex = 4 Then
                    If Val(txtItem(2).Text) <= 0 Then
                        Call MsgBox("Percentage value must be greater than zero.", vbExclamation, GetAppTitle)
                        txtItem(2).SetFocus
                        Exit Sub
                    End If
                End If
            Else
                If cmbItemType.ListIndex <> 2 Then
                    Call MsgBox("Item Type must be Per Item.", vbExclamation, GetAppTitle)
                    cmbItemType.SetFocus
                    Exit Sub
                End If
            End If
        End If
        
        'Validate Deposit Rules
        If cmbApplication.ListIndex = 1 Then
            'Action must equal Dollar Value
            If cmbAction.ListIndex <> 1 Then
                Call MsgBox("Deposit Action must be Dollar Value.", vbExclamation, GetAppTitle)
                cmbAction.SetFocus
                Exit Sub
            End If
            'Item Type must equal Per Item
            If cmbItemType.ListIndex <> 2 Then
                Call MsgBox("Item Type must be per Item.", vbExclamation, GetAppTitle)
                cmbItemType.SetFocus
                Exit Sub
            End If
        End If
        
        'Validate Final Pay Rules
        If cmbApplication.ListIndex = 2 Then
            'Action must be blank
            If cmbAction.ListIndex <> 0 Or cmbItemType.ListIndex <> 0 Then
                Call MsgBox("Final Pay Action/Item Type must be blank.", vbExclamation, GetAppTitle)
                cmbAction.SetFocus
                Exit Sub
            End If
            'Amount must be zero
            If Val(txtItem(2).Text) <> 0 Then
                Call MsgBox("Amount must be zero.", vbExclamation, GetAppTitle)
                txtItem(2).SetFocus
                Exit Sub
            End If
        End If
                
        'Validate numeric text boxes
        For i = 0 To 2
            If Val(txtItem(i)) < 0 Then
                Call MsgBox("Value is Invalid.", vbExclamation, GetAppTitle)
                txtItem(i).SetFocus
                Exit Sub
            End If
        Next i
        
        'Store the value of Application
        Select Case cmbApplication.ListIndex
            Case 0:
                application = "CLX"
            Case 1:
                application = "DEP"
            Case 2:
                application = "FIN"
        End Select
        
        'Store the value of amount/rate
        Select Case cmbAction.ListIndex
        Case 0: 'Blank
            amountRate = 0
        Case 1, 3:  '$Rate / Average
            If Val(txtItem(2).Text) > 0 Then
                amountRate = Val(txtItem(2).Text)
            Else
                amountRate = 0
            End If
        Case 2, 4:     'Percentage
            If Val(txtItem(2).Text) > 0 Then
                amountRate = Val(txtItem(2).Text)
            Else
                amountRate = 1
            End If
        End Select
                
        'Store the value of Item Type
        Select Case cmbItemType.ListIndex
        Case 0:
            txtType = ""
        Case 1:
            txtType = "P"
        Case 2:
            txtType = "I"
        End Select
        
        'Update record
        If gMODIFY Then
            txtSQL$ = "UPDATE trip_cancel_new SET company_code = " & cmbCompany.ItemData(cmbCompany.ListIndex) & ", brand_id = " & cmbBrand.ItemData(cmbBrand.ListIndex) & ", pckg_type = " & cmbPackageType.ItemData(cmbPackageType.ListIndex) & ", tour_market_id = " & cmbTourMarket.ItemData(cmbTourMarket.ListIndex) & ", tour_classification_id = " & cmbTourClassification.ItemData(cmbTourClassification.ListIndex) & ", package_id = " & Val(lblPackage.Tag) & ", contract_type_id = " & cmbContractType.ItemData(cmbContractType.ListIndex) & ", contract_id = " & Val(lblContract.Tag) & ", days_min = " & Val(txtItem(0).Text) & ", days_max = " & Val(txtItem(1).Text) & ", action = " & cmbAction.ItemData(cmbAction.ListIndex) & ", rate = " & amountRate & ", item_type = '" & txtType & "'"
            txtSQL$ = txtSQL$ & " WHERE application = '" & application & "' AND company_code = " & lbl(1).Tag & " AND brand_id = " & lbl(2).Tag & " AND pckg_type = " & lbl(3).Tag & " AND tour_market_id = " & lbl(4).Tag & " AND tour_classification_id = " & lbl(5).Tag & " AND package_id = " & Val(lbl(6).Tag) & " AND contract_type_id = " & lbl(7).Tag & " AND contract_id = " & Val(lbl(8).Tag) & " AND days_min = " & Val(lbl(9).Tag) & " AND days_max = " & Val(lbl(10).Tag) & " AND action = " & lbl(11).Tag & " AND item_type = '" & lbl(13).Tag & "'"
        Else    'Insert record
            txtSQL$ = "INSERT INTO trip_cancel_new (company_code, brand_id, pckg_type, tour_market_id, tour_classification_id, package_id, contract_type_id, contract_id, days_min, days_max, action, rate, item_type, application) "
            txtSQL$ = txtSQL$ & "VALUES(" & cmbCompany.ItemData(cmbCompany.ListIndex) & "," & cmbBrand.ItemData(cmbBrand.ListIndex) & "," & cmbPackageType.ItemData(cmbPackageType.ListIndex) & "," & cmbTourMarket.ItemData(cmbTourMarket.ListIndex) & "," & cmbTourClassification.ItemData(cmbTourClassification.ListIndex) & "," & Val(lblPackage.Tag) & "," & cmbContractType.ItemData(cmbContractType.ListIndex) & "," & Val(lblContract.Tag) & "," & Val(txtItem(0).Text) & "," & Val(txtItem(1).Text) & "," & cmbAction.ItemData(cmbAction.ListIndex) & "," & amountRate & ",'" & txtType$ & "','" & application & "')"
        End If
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then Exit Sub
        Call MsgBox("Your data has been successfully Saved.", vbExclamation, GetAppTitle)
        gCHANGE = True
        Unload Me
    
    Case 2:     'cancel
        gCHANGE = False
        Unload Me
    End Select
    
End Sub
Private Sub Form_Activate()
    
    If Loading Then
        'Load values from previously stored values
        If gMODIFY Then
            'Rule is for a contract
            If Val(lbl(7).Tag) > 0 Or Val(lblContract.Tag) > 0 Then
                opt(1).Value = True
                fme(0).enabled = False
                fme(1).enabled = True
            Else    'Rule is for a package
                opt(0).Value = True
                fme(0).enabled = True
                fme(1).enabled = False
            End If
            cmbApplication.enabled = False
            cmbApplication.ListIndex = Val(lbl(0).Tag) - 1   'Application
            cmbCompany.ListIndex = Val(lbl(1).Tag)           'Company
            cmbBrand.ListIndex = Val(lbl(2).Tag)             'Brand
            cmbPackageType.ListIndex = Val(lbl(3).Tag)       'Package Type
            cmbTourMarket.ListIndex = Val(lbl(4).Tag)        'Market
            cmbTourClassification.ListIndex = Val(lbl(5).Tag)    'Classification
            cmbContractType.ListIndex = Val(lbl(7).Tag)      'Contract Type
            txtItem(0).Text = lbl(9).Tag                    'Days Min
            txtItem(1).Text = lbl(10).Tag                   'Days Max
            cmbAction.ListIndex = Val(lbl(11).Tag)           'Action
            Select Case cmbAction.ListIndex
            Case 0:     'Blank
                lbl(15).Visible = False
                lbl(16).Visible = False
            Case 1, 3:     '$Rate or Average
                lbl(15).Visible = True
                lbl(16).Visible = False
            Case 2, 4:     '%Percentage or %Percentage of Deposit
                lbl(15).Visible = False
                lbl(16).Visible = True
            End Select
            txtItem(2).Text = lbl(12).Tag                   'Amount/Rate
            Select Case lbl(13).Tag                         'Item type
            Case "":
                cmbItemType.ListIndex = 0
            Case "P":
                cmbItemType.ListIndex = 1
            Case "I":
                cmbItemType.ListIndex = 2
            End Select
            fme(2).enabled = False
        Else    'Default values
            cmbApplication.ListIndex = 0
            cmbCompany.ListIndex = 0
            cmbBrand.ListIndex = 0
            cmbPackageType.ListIndex = 0
            cmbTourMarket.ListIndex = 0
            cmbTourClassification.ListIndex = 0
            cmbContractType.ListIndex = 0
            cmbAction.ListIndex = 0
            cmbItemType.ListIndex = 0
            lblPackage.Caption = ""
            lblPackage.Tag = "0"
            lblContract.Caption = ""
            lblContract.Tag = "0"
            lbl(15).Visible = False
            lbl(16).Visible = False
            opt(0).Value = True
            fme(0).enabled = True
            fme(1).enabled = False
            fme(2).enabled = True
        End If
        Loading = False
    End If
    
End Sub
Private Sub Form_Load()
Dim txtSQL$

    'Load Application combo box
    cmbApplication.AddItem "Cancellation Rule"
    cmbApplication.ItemData(cmbApplication.NewIndex) = 1
    cmbApplication.AddItem "Deposit Rule"
    cmbApplication.ItemData(cmbApplication.NewIndex) = 2
    cmbApplication.AddItem "Final Pay Rule"
    cmbApplication.ItemData(cmbApplication.NewIndex) = 3
    
    'Load Company combo box
    txtSQL$ = "SELECT company_code, company_name FROM company ORDER by company_code"
    Call LoadBox_wText(cmbCompany, txtSQL, 0, "")
        
    'Load Brand combo box
    txtSQL$ = "SELECT lookup.id, description FROM lookup WHERE type = 'BRAND TYPE' AND lookup.id > 0 ORDER BY lookup.description"
    Call LoadBox_wText(cmbBrand, txtSQL$, 0, "")
        
    'Load Package Type combo box
    txtSQL$ = "SELECT lookup.id, description FROM lookup WHERE type = 'PACKAGE TYPE' AND lookup.id > 0 ORDER BY lookup.description"
    Call LoadBox_wText(cmbPackageType, txtSQL$, 0, "")
    
    'Load Tour Market combo box
    txtSQL$ = "SELECT lookup.id, description FROM lookup WHERE type = 'TOUR MARKET TYPE' AND lookup.id > 0 ORDER BY lookup.description"
    Call LoadBox_wText(cmbTourMarket, txtSQL$, 0, "")
    
    'Load Tour Classification combo box
    txtSQL$ = "SELECT lookup.id, description FROM lookup WHERE type = 'TOUR CLASSIFICATION TYPE' AND lookup.id > 0 ORDER BY lookup.description"
    Call LoadBox_wText(cmbTourClassification, txtSQL$, 0, "")
    
    'Load Contract Type combo box
    txtSQL$ = "SELECT lookup.id, description FROM lookup WHERE type = 'CONTRACT TYPE' AND lookup.id NOT IN (0, 3, 6, 9, 11) ORDER BY lookup.description"
    Call LoadBox_wText(cmbContractType, txtSQL$, 0, "")
    
    'Load Cancellation Action combo box
    cmbAction.AddItem ""
    cmbAction.ItemData(cmbAction.NewIndex) = 0
    cmbAction.AddItem "Dollar Value"
    cmbAction.ItemData(cmbAction.NewIndex) = 1
    cmbAction.AddItem "Percentage of Booking Value"
    cmbAction.ItemData(cmbAction.NewIndex) = 2
    cmbAction.AddItem "Average Amount"
    cmbAction.ItemData(cmbAction.NewIndex) = 3
    cmbAction.AddItem "Percentage of Deposit Amount"
    cmbAction.ItemData(cmbAction.NewIndex) = 4
    
    'Load Item Type combo box
    cmbItemType.AddItem ""
    cmbItemType.ItemData(cmbItemType.NewIndex) = 0
    cmbItemType.AddItem "Per Person"
    cmbItemType.ItemData(cmbItemType.NewIndex) = 1
    cmbItemType.AddItem "Per Item"
    cmbItemType.ItemData(cmbItemType.NewIndex) = 2
    
    lbl(15).Visible = False
    lbl(16).Visible = False

    Loading = True
    
    btnSel(0).enabled = False
    flemnu(0).enabled = False
            
End Sub
Private Sub opt_Click(Index As Integer)
    If Loading Then Exit Sub
    If Not gMODIFY Then
        If Index = 0 Then   'Rule is for a package(s)
            fme(0).enabled = True
            fme(1).enabled = False
            'Re-initialise values
            cmbContractType.ListIndex = 0
            lblContract.Caption = ""
            lblContract.Tag = "0"
        Else   'Rule is for a contract(s)
            fme(0).enabled = False
            fme(1).enabled = True
            'Re-initialise values
            cmbBrand.ListIndex = 0
            cmbPackageType.ListIndex = 0
            cmbTourMarket.ListIndex = 0
            cmbTourClassification.ListIndex = 0
            lblPackage.Caption = ""
            lblPackage.Tag = "0"
        End If
    End If
End Sub
Private Sub txtitem_Change(Index As Integer)
    btnSel(0).enabled = True
    flemnu(0).enabled = True
End Sub
