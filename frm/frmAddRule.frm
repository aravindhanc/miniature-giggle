VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAddRule 
   Caption         =   "Rule"
   ClientHeight    =   9015
   ClientLeft      =   2055
   ClientTop       =   1350
   ClientWidth     =   9315
   Icon            =   "frmAddRule.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   9015
   ScaleWidth      =   9315
   Begin VB.Frame Frame3 
      Height          =   1695
      Left            =   120
      TabIndex        =   52
      Top             =   3480
      Width           =   9015
      Begin VB.Frame Frame1 
         Height          =   1455
         Left            =   120
         TabIndex        =   53
         Top             =   120
         Width           =   8775
         Begin VB.OptionButton optRule 
            Caption         =   "Use Date Rule"
            Height          =   255
            Index           =   1
            Left            =   5640
            TabIndex        =   11
            Top             =   240
            Width           =   1695
         End
         Begin VB.OptionButton optRule 
            Caption         =   "Use Min/Max Rule"
            Height          =   255
            Index           =   0
            Left            =   240
            TabIndex        =   10
            Top             =   240
            Value           =   -1  'True
            Width           =   1695
         End
         Begin VB.TextBox txtItem 
            Height          =   255
            Index           =   0
            Left            =   1080
            MaxLength       =   3
            TabIndex        =   12
            Text            =   "0"
            Top             =   1080
            Width           =   495
         End
         Begin VB.TextBox txtItem 
            Height          =   255
            Index           =   1
            Left            =   2640
            MaxLength       =   3
            TabIndex        =   13
            Text            =   "0"
            Top             =   1080
            Width           =   495
         End
         Begin MSComCtl2.DTPicker dtRuleDate 
            Height          =   300
            Left            =   7200
            TabIndex        =   58
            Top             =   1035
            Width           =   1395
            _ExtentX        =   2461
            _ExtentY        =   529
            _Version        =   393216
            Format          =   70385665
            CurrentDate     =   36804
         End
         Begin VB.Label lblRuleDate 
            Alignment       =   1  'Right Justify
            Caption         =   "Final Payment Date:"
            Height          =   255
            Left            =   5160
            TabIndex        =   59
            Top             =   1080
            Width           =   1935
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Min Days:"
            Height          =   255
            Index           =   10
            Left            =   120
            TabIndex        =   57
            Top             =   1080
            Width           =   855
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Max Days:"
            Height          =   255
            Index           =   19
            Left            =   1680
            TabIndex        =   56
            Top             =   1080
            Width           =   855
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Contract:"
            Height          =   255
            Index           =   12
            Left            =   120
            TabIndex        =   55
            Top             =   720
            Width           =   855
         End
         Begin VB.Label lblDesc 
            Caption         =   "lblContract/Package"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   1080
            TabIndex        =   54
            Top             =   720
            Width           =   7455
         End
      End
   End
   Begin VB.TextBox txtRuleNo 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   5160
      TabIndex        =   51
      Top             =   1080
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.Frame fraDates 
      Caption         =   "Departure Date Ranges"
      Height          =   855
      Index           =   1
      Left            =   120
      TabIndex        =   48
      Top             =   6240
      Width           =   8625
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   300
         Index           =   2
         Left            =   840
         TabIndex        =   18
         Top             =   360
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   529
         _Version        =   393216
         Format          =   70385665
         CurrentDate     =   36804
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   300
         Index           =   3
         Left            =   3000
         TabIndex        =   19
         Top             =   360
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   529
         _Version        =   393216
         Format          =   70385665
         CurrentDate     =   36804
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "F&rom:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   21
         Left            =   240
         TabIndex        =   50
         Top             =   390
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
         Index           =   20
         Left            =   2640
         TabIndex        =   49
         Top             =   390
         Width           =   255
      End
   End
   Begin VB.Frame fraDates 
      Caption         =   "Booking Creation Date Ranges"
      Height          =   855
      Index           =   0
      Left            =   120
      TabIndex        =   45
      Top             =   5280
      Width           =   8625
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   300
         Index           =   0
         Left            =   840
         TabIndex        =   16
         Top             =   360
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   529
         _Version        =   393216
         Format          =   70385665
         CurrentDate     =   36804
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   300
         Index           =   1
         Left            =   3000
         TabIndex        =   17
         Top             =   360
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   529
         _Version        =   393216
         Format          =   70385665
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
         Index           =   18
         Left            =   2640
         TabIndex        =   47
         Top             =   390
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
         Index           =   2
         Left            =   240
         TabIndex        =   46
         Top             =   390
         Width           =   495
      End
   End
   Begin VB.ComboBox cmbCurrency 
      Height          =   315
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   1200
      Width           =   3135
   End
   Begin VB.ComboBox cmbCustType 
      Height          =   315
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   840
      Width           =   3135
   End
   Begin VB.Frame Frame2 
      Caption         =   "Rule Calculation"
      Height          =   1095
      Left            =   120
      TabIndex        =   28
      Top             =   7200
      Width           =   8655
      Begin VB.ComboBox cmbAction 
         Height          =   315
         Left            =   1080
         Style           =   2  'Dropdown List
         TabIndex        =   20
         Top             =   240
         Width           =   3135
      End
      Begin VB.TextBox txtItem 
         Height          =   255
         Index           =   2
         Left            =   5280
         TabIndex        =   22
         Text            =   "0"
         Top             =   600
         Width           =   855
      End
      Begin VB.ComboBox cmbType 
         Height          =   315
         ItemData        =   "frmAddRule.frx":000C
         Left            =   1080
         List            =   "frmAddRule.frx":0019
         Style           =   2  'Dropdown List
         TabIndex        =   21
         Top             =   600
         Width           =   3135
      End
      Begin VB.Label lbl 
         Caption         =   "$"
         ForeColor       =   &H000000FF&
         Height          =   255
         Index           =   6
         Left            =   6240
         TabIndex        =   32
         Top             =   600
         Width           =   255
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Action:"
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   29
         Top             =   240
         Width           =   735
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Amount:"
         Height          =   255
         Index           =   4
         Left            =   4320
         TabIndex        =   31
         Top             =   600
         Width           =   855
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Item Type:"
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   30
         Top             =   600
         Width           =   855
      End
   End
   Begin VB.ComboBox cmbCustMkt 
      Height          =   315
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   480
      Width           =   3135
   End
   Begin VB.ComboBox cmbComp 
      Height          =   315
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   120
      Width           =   3135
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   495
      Left            =   0
      ScaleHeight     =   495
      ScaleWidth      =   9315
      TabIndex        =   33
      Top             =   8520
      Width           =   9315
      Begin VB.CommandButton btnSel 
         Caption         =   "&Save"
         Height          =   375
         Index           =   0
         Left            =   2400
         TabIndex        =   23
         Top             =   0
         Width           =   1095
      End
      Begin VB.CommandButton btnSel 
         Caption         =   "&Cancel"
         Height          =   375
         Index           =   2
         Left            =   3840
         TabIndex        =   24
         Top             =   0
         Width           =   1095
      End
   End
   Begin VB.Frame fme 
      Caption         =   "This rule will apply to these package types"
      ForeColor       =   &H00004080&
      Height          =   1095
      Index           =   1
      Left            =   240
      TabIndex        =   34
      Top             =   2040
      Width           =   8415
      Begin VB.ComboBox cmbTourClass 
         Height          =   315
         Left            =   5520
         Style           =   2  'Dropdown List
         TabIndex        =   9
         Top             =   600
         Width           =   2775
      End
      Begin VB.ComboBox cmbPckgType 
         Height          =   315
         Left            =   5520
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   240
         Width           =   2775
      End
      Begin VB.ComboBox cmbTourMarket 
         Height          =   315
         Left            =   1200
         Style           =   2  'Dropdown List
         TabIndex        =   8
         Top             =   600
         Width           =   2655
      End
      Begin VB.ComboBox cmbBrand 
         Height          =   315
         Left            =   1200
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   240
         Width           =   2655
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Tour Classification:"
         Height          =   255
         Index           =   17
         Left            =   4080
         TabIndex        =   39
         Top             =   600
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Tour Market:"
         Height          =   255
         Index           =   16
         Left            =   120
         TabIndex        =   38
         Top             =   600
         Width           =   975
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Package Type:"
         Height          =   255
         Index           =   15
         Left            =   4320
         TabIndex        =   37
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Brand:"
         Height          =   255
         Index           =   14
         Left            =   480
         TabIndex        =   36
         Top             =   240
         Width           =   615
      End
   End
   Begin VB.Frame fme 
      Caption         =   "This rule will apply to these contract types"
      ForeColor       =   &H000000FF&
      Height          =   1095
      Index           =   2
      Left            =   240
      TabIndex        =   40
      Top             =   2040
      Width           =   8415
      Begin VB.ComboBox cmbMiscType 
         Height          =   315
         Left            =   1320
         Style           =   2  'Dropdown List
         TabIndex        =   15
         Top             =   600
         Width           =   3135
      End
      Begin VB.ComboBox cmbContType 
         Height          =   315
         Left            =   1320
         Style           =   2  'Dropdown List
         TabIndex        =   14
         Top             =   240
         Width           =   3135
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Misc. Type:"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   42
         Top             =   600
         Width           =   1095
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Contract Type:"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   41
         Top             =   240
         Width           =   1095
      End
   End
   Begin VB.Frame fme 
      Caption         =   "This rule will apply to all services"
      ForeColor       =   &H000000FF&
      Height          =   1095
      Index           =   0
      Left            =   240
      TabIndex        =   43
      Top             =   2040
      Width           =   8415
   End
   Begin MSComctlLib.TabStrip TabStrip1 
      Height          =   1695
      Left            =   120
      TabIndex        =   5
      Top             =   1680
      Width           =   8655
      _ExtentX        =   15266
      _ExtentY        =   2990
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   3
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "All Services"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Package"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Contract"
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Currency:"
      Height          =   255
      Index           =   7
      Left            =   480
      TabIndex        =   44
      Top             =   1200
      Width           =   855
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Customer Type:"
      Height          =   255
      Index           =   13
      Left            =   120
      TabIndex        =   35
      Top             =   840
      Width           =   1215
   End
   Begin VB.Label lblCust 
      Caption         =   "lblCust"
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   6120
      TabIndex        =   27
      Top             =   360
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Customer:"
      Height          =   255
      Index           =   11
      Left            =   5160
      TabIndex        =   26
      Top             =   360
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Customer Market:"
      Height          =   255
      Index           =   9
      Left            =   0
      TabIndex        =   25
      Top             =   480
      Width           =   1335
   End
   Begin VB.Label x 
      Alignment       =   1  'Right Justify
      Caption         =   "Company:"
      Height          =   255
      Index           =   8
      Left            =   480
      TabIndex        =   0
      Top             =   120
      Width           =   855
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
Attribute VB_Name = "frmAddRule"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Boolean
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long


Private Sub btnsel_Click(Index As Integer)
    
    Call flemnu_Click(Index)
    
End Sub


Private Sub cmbAction_Click()
    
    cmbType.clear
    If Me.Tag = "CLX" Then
        Select Case cmbAction.ListIndex
        Case 0: '$Rate
            cmbType.AddItem "Per Person"
            cmbType.AddItem "Per Item"
            'Not Required
            'cmbType.AddItem "Customer Deposit"
            lbl(6).Caption = "$"
        Case 1: 'Percentage
            cmbType.AddItem "Per Person"
            cmbType.AddItem "Per Item"
            lbl(6).Caption = "%"
        Case 2: 'Average
            cmbType.AddItem "Per Item"
            lbl(6).Caption = "$"
        End Select
        cmbType.ListIndex = 0
    ElseIf Me.Tag = "DEP" Then
        Select Case cmbAction.ListIndex
        Case 0: '$Rate
            cmbType.AddItem "Per Person"
            cmbType.AddItem "Per Item"
            lbl(6).Caption = "$"
        Case 1: 'Percentage
            cmbType.AddItem "Per Person"
            cmbType.AddItem "Per Item"
            lbl(6).Caption = "%"
        End Select
        cmbType.ListIndex = 0
    End If
        
    btnSel(0).enabled = True
    flemnu(0).enabled = True
       
End Sub


Private Sub cmbBrand_Click()
    If Loading Then Exit Sub
    
    btnSel(0).enabled = True
    flemnu(0).enabled = True

End Sub

Private Sub cmbComp_Click()

    If Loading Then Exit Sub
    
    btnSel(0).enabled = True
    flemnu(0).enabled = True
    
End Sub



Private Sub cmbContType_Click()
    Dim txtSQL$
    If Loading Then Exit Sub
    
    'load misc category
    cmbMiscType.clear
    If cmbContType.ItemData(cmbContType.ListIndex) = 5 Then
        txtSQL$ = "SELECT id, description FROM lookup WHERE lookup.type = 'MISC CATEGORY' AND id > 0"
        Call LoadBox_wText(cmbMiscType, txtSQL, 0, vALL)
    Else
        cmbMiscType.AddItem vALL
        cmbMiscType.ItemData(cmbMiscType.NewIndex) = 0
        cmbMiscType.ListIndex = 0
    End If
    
    btnSel(0).enabled = True
    flemnu(0).enabled = True

End Sub

Private Sub cmbCurrency_Click()
    If Loading Then Exit Sub
    
    btnSel(0).enabled = True
    flemnu(0).enabled = True

End Sub

Private Sub cmbCustMkt_Click()
    If Loading Then Exit Sub
    
    btnSel(0).enabled = True
    flemnu(0).enabled = True

End Sub

Private Sub cmbCustType_Click()
    If Loading Then Exit Sub
    
    btnSel(0).enabled = True
    flemnu(0).enabled = True

End Sub

Private Sub cmbMiscType_Click()
    If Loading Then Exit Sub
    
    btnSel(0).enabled = True
    flemnu(0).enabled = True

End Sub

Private Sub cmbPckgType_Click()

    If Loading Then Exit Sub
    
    btnSel(0).enabled = True
    flemnu(0).enabled = True
    
End Sub

Private Sub cmbTourClass_Click()
    If Loading Then Exit Sub
    
    btnSel(0).enabled = True
    flemnu(0).enabled = True

End Sub

Private Sub cmbTourMarket_Click()
    If Loading Then Exit Sub
    
    btnSel(0).enabled = True
    flemnu(0).enabled = True

End Sub

Private Sub cmbType_Click()
    If Loading Then Exit Sub
    
    btnSel(0).enabled = True
    flemnu(0).enabled = True
End Sub

Private Sub dtPick_Change(Index As Integer)
    btnSel(0).enabled = True
    flemnu(0).enabled = True
End Sub

Private Sub dtPick_Click(Index As Integer)
    btnSel(0).enabled = True
    flemnu(0).enabled = True
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$
Dim i As Integer
Dim txtType$
Dim brand As Integer
Dim pckgType As Integer
Dim tourMarket As Integer
Dim tourClass As Integer
Dim contractType As Integer
Dim miscType As Integer
Dim contract As Long
Dim package As Long
Dim Curr As String

    Select Case Index
    Case 0:     'save
        For i = 0 To 2
            If Not IsNumeric(txtItem(i)) Or Val(txtItem(i)) < 0 Then
                Call MsgBox("A number >= 0 must be entered in this field.", vbExclamation, GetAppTitle)
                txtItem(i).SetFocus
                Exit Sub
            End If
        Next i
        
        If DTPick(0).Value > DTPick(1).Value Then
            Call MsgBox("Invalid booking date range. End Date is before Begin Date.", vbExclamation)
            Exit Sub
        End If
        If DTPick(2).Value > DTPick(3).Value Then
            Call MsgBox("Invalid departure date range. End Date is before Begin Date.", vbExclamation)
            Exit Sub
        End If
            
        If Me.Tag = "FIN" Then
            If optRule(1).Value = True Then
                If CDate(Format(dtRuleDate.Value, gDateFmt)) < CDate(Format(Now, gDateFmt)) Then
                    Call MsgBox("Rule Date must be greater than current date.", vbExclamation)
                    Exit Sub
                End If
                txtItem(0).Text = "0"
            Else
                dtRuleDate.Value = Format("01 Jan 2000", gDateFmt)
            End If
        Else
            dtRuleDate.Value = Format("01 Jan 2000", gDateFmt)
        End If
        
        Select Case cmbType.Text
        Case "Per Person"
            txtType$ = "P"
        Case "Per Item"
            txtType$ = "I"
        Case "Customer Deposit"
            txtType$ = "D"
        End Select
                
        'If rule is not for a specific package/contract
        If frmRule.lstRule.Tag = "" Then
            'Rule is applicable to all services
            If TabStrip1.SelectedItem.Index - 1 = 0 Then
                brand = 0
                pckgType = 0
                tourMarket = 0
                tourClass = 0
                contractType = 0
                miscType = 0
            'Rule is applicable to packages
            ElseIf TabStrip1.SelectedItem.Index - 1 = 1 Then
                brand = cmbBrand.ItemData(cmbBrand.ListIndex)
                pckgType = cmbPckgType.ItemData(cmbPckgType.ListIndex)
                tourMarket = cmbTourMarket.ItemData(cmbTourMarket.ListIndex)
                tourClass = cmbTourClass.ItemData(cmbTourClass.ListIndex)
                contractType = 0
                miscType = 0
            'Rule is applicable to contracts
            Else
                brand = 0
                pckgType = 0
                tourMarket = 0
                tourClass = 0
                contractType = cmbContType.ItemData(cmbContType.ListIndex)
                miscType = cmbMiscType.ItemData(cmbMiscType.ListIndex)
            End If
            contract = 0
            package = 0
        Else
            'Rule is for a contract
            If frmRule.lstRule.Tag = "C" Then
                brand = 0
                pckgType = 0
                tourMarket = 0
                tourClass = 0
                contractType = 0
                miscType = 0
                contract = Val(lblDesc.Tag)
                package = 0
            Else   'Rule is for a package
                brand = 0
                pckgType = 0
                tourMarket = 0
                tourClass = 0
                contractType = 0
                miscType = 0
                package = Val(lblDesc.Tag)
                contract = 0
            End If
        End If
        
        If InStr(cmbCurrency.Text, " - ") > 0 Then
            Curr = Left$(cmbCurrency.Text, InStr(cmbCurrency.Text, " - ") - 1)
        Else
            Curr = "All"
        End If

        If gMODIFY Then
            'Ensure this rule does not already exist.
            txtSQL$ = "SELECT * FROM trip_rule " & _
                    " WHERE rule_type = '" & Me.Tag & "'" & _
                    " AND company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & _
                    " AND cust_market = " & cmbCustMkt.ItemData(cmbCustMkt.ListIndex) & _
                    " AND cust_type = " & cmbCustType.ItemData(cmbCustType.ListIndex) & _
                    " AND brand = " & brand & _
                    " AND pckg_type = " & pckgType & _
                    " AND tour_market = " & tourMarket & _
                    " AND tour_class = " & tourClass & _
                    " AND contract_type = " & contractType & _
                    " AND misc_type = " & miscType & _
                    " AND package_id = " & package & _
                    " AND contract_id = " & contract & _
                    " AND days_min = " & Val(txtItem(0).Text) & _
                    " AND days_max = " & Val(txtItem(1).Text) & _
                    " AND action = " & cmbAction.ListIndex + 1 & _
                    " AND item_type = '" & txtType$ & _
                    "' AND sale_curr = '" & Curr & _
                    "' AND amount = " & Val(txtItem(2).Text) & _
                    " AND create_start_date = convert(datetime, '" & DTPick(0).Value & "')" & _
                    " AND create_end_date = convert(datetime, '" & DTPick(1).Value & "')" & _
                    " AND dep_start_date = convert(datetime, '" & DTPick(2).Value & "')" & _
                    " AND dep_end_date = convert(datetime, '" & DTPick(3).Value & "')" & _
                    " AND rule_date = convert(datetime, '" & dtRuleDate.Value & "')"
                    
            If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
                Call MsgBox("The rule you are creating already exists.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            txtSQL$ = "UPDATE trip_rule " & _
                        " SET company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & _
                        ", cust_market = " & cmbCustMkt.ItemData(cmbCustMkt.ListIndex) & _
                        ", cust_type = " & cmbCustType.ItemData(cmbCustType.ListIndex) & _
                        ", brand = " & brand & _
                        ", pckg_type = " & pckgType & _
                        ", tour_market = " & tourMarket & _
                        ", tour_class = " & tourClass & _
                        ", contract_type = " & contractType & _
                        ", misc_type = " & miscType & _
                        ", package_id = " & package & _
                        ", contract_id = " & contract & _
                        ", days_min = " & Val(txtItem(0).Text) & _
                        ", days_max = " & Val(txtItem(1).Text) & _
                        ", action = " & cmbAction.ListIndex + 1 & _
                        ", item_type = '" & txtType$ & _
                        "', sale_curr = '" & Curr & _
                        "', amount = " & Val(txtItem(2).Text) & _
                        ", create_start_date = convert(datetime, '" & DTPick(0).Value & "')" & _
                        ", create_end_date = convert(datetime, '" & DTPick(1).Value & "')" & _
                        ", dep_start_date = convert(datetime, '" & DTPick(2).Value & "')" & _
                        ", dep_end_date = convert(datetime, '" & DTPick(3).Value & "')" & _
                        ", rule_date = convert(datetime, '" & dtRuleDate.Value & "')"
            txtSQL$ = txtSQL$ & " WHERE rule_no = " & txtRuleNo.Text
        Else
            'Ensure this rule does not already exist.
            txtSQL$ = "SELECT * FROM trip_rule " & _
                    " WHERE rule_type = '" & Me.Tag & "'" & _
                    " AND company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & _
                    " AND cust_market = " & cmbCustMkt.ItemData(cmbCustMkt.ListIndex) & _
                    " AND cust_type = " & cmbCustType.ItemData(cmbCustType.ListIndex) & _
                    " AND brand = " & brand & _
                    " AND pckg_type = " & pckgType & _
                    " AND tour_market = " & tourMarket & _
                    " AND tour_class = " & tourClass & _
                    " AND contract_type = " & contractType & _
                    " AND misc_type = " & miscType & _
                    " AND package_id = " & package & _
                    " AND contract_id = " & contract & _
                    " AND days_min = " & Val(txtItem(0).Text) & _
                    " AND days_max = " & Val(txtItem(1).Text) & _
                    " AND action = " & cmbAction.ListIndex + 1 & _
                    " AND item_type = '" & txtType$ & _
                    "' AND sale_curr = '" & Curr & _
                    "' AND amount = " & Val(txtItem(2).Text) & _
                    " AND create_start_date = convert(datetime, '" & DTPick(0).Value & "')" & _
                    " AND create_end_date = convert(datetime, '" & DTPick(1).Value & "')" & _
                    " AND dep_start_date = convert(datetime, '" & DTPick(2).Value & "')" & _
                    " AND dep_end_date = convert(datetime, '" & DTPick(3).Value & "')" & _
                    " AND rule_date = convert(datetime, '" & dtRuleDate.Value & "')"
            If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
                Call MsgBox("The rule you are creating already exists.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            txtSQL$ = "INSERT INTO trip_rule (rule_type, company_code, cust_market, cust_type, brand, pckg_type, tour_market, tour_class, contract_type, misc_type, package_id, contract_id, days_min, days_max, action, item_type, sale_curr, amount, create_start_date, create_end_date, dep_start_date, dep_end_date, rule_date)"
            txtSQL$ = txtSQL$ & " VALUES ('" & Me.Tag & "', " & cmbComp.ItemData(cmbComp.ListIndex) & ", " & cmbCustMkt.ItemData(cmbCustMkt.ListIndex) & ", " & cmbCustType.ItemData(cmbCustType.ListIndex) & ", " & brand & ", " & pckgType & ", " & tourMarket & ", " & tourClass & ", " & contractType & ", " & miscType & ", " & package & ", " & contract & ", " & Val(txtItem(0).Text) & ", " & Val(txtItem(1).Text) & ", " & cmbAction.ListIndex + 1 & ", '" & txtType$ & "', '" & Curr & "', " & Val(txtItem(2).Text) & ", convert(datetime, '" & DTPick(0).Value & "'), convert(datetime, '" & DTPick(1).Value & "'), convert(datetime, '" & DTPick(2).Value & "'), convert(datetime, '" & DTPick(3).Value & "'), convert(datetime, '" & dtRuleDate.Value & "'))"
        End If
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then Exit Sub
        
        Call MsgBox("Your data has been successfully Saved.", vbExclamation, GetAppTitle)
        gCHANGE = True
    
    Case 2:     'cancel
        
    End Select
    Unload Me
    
End Sub

Private Sub Form_Activate()
Dim txtSQL$

    If Loading Then
        Loading = False
        
        Select Case Me.Tag
        Case "CLX":
            cmbAction.AddItem "$ Rate"
            cmbAction.ItemData(cmbAction.NewIndex) = 1
            cmbAction.AddItem "Percentage"
            cmbAction.ItemData(cmbAction.NewIndex) = 2
            'Not Required
            'cmbAction.AddItem "Average"
            'cmbAction.ItemData(cmbAction.NewIndex) = 3
            cmbAction.ListIndex = 0
        Case "DEP"
            cmbAction.AddItem "$ Rate"
            cmbAction.ItemData(cmbAction.NewIndex) = 1
            cmbAction.AddItem "Percentage"
            cmbAction.ItemData(cmbAction.NewIndex) = 2
            cmbAction.ListIndex = 0
            txtItem(1).Text = 0
            txtItem(1).enabled = False
        Case "FIN"
            txtItem(1).Text = 0
            txtItem(1).enabled = False
            Frame2.enabled = False
        End Select
            
        Call cmbAction_Click
        
        If gMODIFY Then
            Call ChooseItem(cmbComp, Val(cmbComp.Tag))
            Call ChooseItem(cmbCustMkt, Val(cmbCustMkt.Tag))
            Call ChooseItem(cmbCustType, Val(cmbCustType.Tag))
            'If rule is NOT for a specific package/contract
            If frmRule.lstRule.Tag = "" Then
                 TabStrip1.enabled = True
                'Rule is for all services
                If Val(cmbBrand.Tag) = 0 And Val(cmbPckgType.Tag) = 0 And Val(cmbTourMarket.Tag) = 0 And Val(cmbTourClass.Tag) = 0 And Val(cmbContType.Tag) = 0 And Val(cmbMiscType.Tag) = 0 Then
                    Set TabStrip1.SelectedItem = TabStrip1.tabs(1)
                    Call ChooseItem(cmbBrand, Val(cmbBrand.Tag))
                    Call ChooseItem(cmbPckgType, Val(cmbPckgType.Tag))
                    Call ChooseItem(cmbTourMarket, Val(cmbTourMarket.Tag))
                    Call ChooseItem(cmbTourClass, Val(cmbTourClass.Tag))
                    Call ChooseItem(cmbContType, Val(cmbContType.Tag))
                    Call ChooseItem(cmbMiscType, Val(cmbMiscType.Tag))
                'Rule is for packages
                ElseIf Val(cmbBrand.Tag) <> 0 Or Val(cmbPckgType.Tag) <> 0 Or Val(cmbTourMarket.Tag) <> 0 Or Val(cmbTourClass.Tag) <> 0 And (Val(cmbContType.Tag) = 0) Then
                    Set TabStrip1.SelectedItem = TabStrip1.tabs(2)
                    Call ChooseItem(cmbBrand, Val(cmbBrand.Tag))
                    Call ChooseItem(cmbPckgType, Val(cmbPckgType.Tag))
                    Call ChooseItem(cmbTourMarket, Val(cmbTourMarket.Tag))
                    Call ChooseItem(cmbTourClass, Val(cmbTourClass.Tag))
                    Call ChooseItem(cmbContType, Val(cmbContType.Tag))
                    Call ChooseItem(cmbMiscType, Val(cmbMiscType.Tag))
                'Rule is for contracts
                ElseIf Val(cmbBrand.Tag) = 0 And Val(cmbPckgType.Tag) = 0 And Val(cmbTourMarket.Tag) = 0 And Val(cmbTourClass.Tag) = 0 And (Val(cmbContType.Tag) <> 0) Then
                    Set TabStrip1.SelectedItem = TabStrip1.tabs(3)
                    Call ChooseItem(cmbBrand, Val(cmbBrand.Tag))
                    Call ChooseItem(cmbPckgType, Val(cmbPckgType.Tag))
                    Call ChooseItem(cmbTourMarket, Val(cmbTourMarket.Tag))
                    Call ChooseItem(cmbTourClass, Val(cmbTourClass.Tag))
                    Call ChooseItem(cmbContType, Val(cmbContType.Tag))
                    Call ChooseItem(cmbMiscType, Val(cmbMiscType.Tag))
                End If
            Else    'Rule is for a specific package/contract
                    fme(0).Visible = False
                    fme(1).Visible = False
                    fme(2).Visible = False
                    TabStrip1.enabled = False
                    TabStrip1.Visible = False
            End If
            txtItem(0).Text = Val(txtItem(0).Tag)
            txtItem(1).Text = Val(txtItem(1).Tag)
            cmbAction.ListIndex = Val(cmbAction.Tag) - 1
            Select Case frmAddRule.cmbType.Tag
            Case "P"
                frmAddRule.cmbType.ListIndex = 0
            Case "I"
                frmAddRule.cmbType.ListIndex = 1
            Case "D"
                frmAddRule.cmbType.ListIndex = 2
            End Select
            Call ChooseText_wDash(cmbCurrency, cmbCurrency.Tag)
            txtItem(2).Text = Val(txtItem(2).Tag)
        Else
            If frmRule.lstRule.Tag = "" Then
                fme(0).Visible = True
                fme(1).Visible = True
                fme(2).Visible = True
                TabStrip1.enabled = True
                TabStrip1.Visible = True
            Else
                fme(0).Visible = False
                fme(1).Visible = False
                fme(2).Visible = False
                TabStrip1.enabled = False
                TabStrip1.Visible = False
            End If
        End If
        
    End If
    btnSel(0).enabled = False
    flemnu(0).enabled = False
    
End Sub

Private Sub Form_Load()
Dim txtSQL$
   
    gCHANGE = False
    Loading = True
    'load companies
    txtSQL$ = "SELECT company_code, company_name FROM company ORDER BY company_code"
    Call LoadBox_wText(cmbComp, txtSQL$, 0, vALL)
    
    'load customer markets
    txtSQL$ = "select id, description from lookup where id > 0 and type = 'CUSTOMER MARKET' order by description"
    Call LoadBox_wText(cmbCustMkt, txtSQL$, 0, vALL)
    
    'load customer types
    txtSQL$ = "select id, description from lookup where id > 0 and type = 'CUSTOMER' order by description"
    Call LoadBox_wText(cmbCustType, txtSQL$, 0, vALL)
    
    'load brands
    txtSQL$ = "select id, description from lookup where id > 0 and type = 'BRAND TYPE' order by description"
    Call LoadBox_wText(cmbBrand, txtSQL, 0, vALL)
    
    'load product types
    txtSQL$ = "select id, description from lookup where id > 0 and type = 'PACKAGE TYPE' order by description"
    Call LoadBox_wText(cmbPckgType, txtSQL, 0, vALL)
    
    'load tour markets
    txtSQL$ = "select id, description from lookup where id > 0 and type = 'TOUR MARKET TYPE' order by description"
    Call LoadBox_wText(cmbTourMarket, txtSQL, 0, vALL)
    
    'load tour classification
    txtSQL$ = "select id, description from lookup where id > 0 and type = 'TOUR CLASSIFICATION TYPE' order by description"
    Call LoadBox_wText(cmbTourClass, txtSQL, 0, vALL)
    
    'load contract types
    txtSQL$ = "select id, description from lookup where id NOT IN (0, 3, 6, 9, 11) and type = 'CONTRACT TYPE' order by description"
    Call LoadBox_wText(cmbContType, txtSQL, 0, vALL)
            
    'Initialise misc types
    cmbMiscType.AddItem vALL
    cmbMiscType.ItemData(cmbMiscType.NewIndex) = 0
    cmbMiscType.ListIndex = 0
            
    'load currencies
    txtSQL$ = "SELECT DISTINCT 0, currency_code + ' - ' + description FROM curr WHERE currency_type = 2 ORDER BY currency_code + ' - ' + description"     '2 = Product Currency
    Call LoadBox_wText(cmbCurrency, txtSQL$, 0, vALL)
            
    DTPick(0).Format = dtpCustom
    DTPick(0).CustomFormat = gDateFmt
    DTPick(0).Value = Format(Now, gDateFmt)
    DTPick(1).Format = dtpCustom
    DTPick(1).CustomFormat = gDateFmt
    DTPick(1).Value = Format("31 Dec 2050", gDateFmt)
    DTPick(2).Format = dtpCustom
    DTPick(2).CustomFormat = gDateFmt
    DTPick(2).Value = Format(Now, gDateFmt)
    DTPick(3).Format = dtpCustom
    DTPick(3).CustomFormat = gDateFmt
    DTPick(3).Value = Format("31 Dec 2050", gDateFmt)
    dtRuleDate.Format = dtpCustom
    dtRuleDate.CustomFormat = gDateFmt
    dtRuleDate.Value = Format("01 Jan 2000", gDateFmt)
            
    fme(0).ZOrder 0
    
    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub optRule_Click(Index As Integer)
    If Index = 0 Then
        dtRuleDate.enabled = False
        txtItem(0).enabled = True
    Else
        dtRuleDate.enabled = True
        txtItem(0).enabled = False
    End If
End Sub

Private Sub TabStrip1_Click()
    fme(TabStrip1.SelectedItem.Index - 1).ZOrder 0
    btnSel(0).enabled = True
    flemnu(0).enabled = True
End Sub

Private Sub txtitem_Change(Index As Integer)

    btnSel(0).enabled = True
    flemnu(0).enabled = True
    
End Sub

Private Sub txtItem_GotFocus(Index As Integer)

    txtItem(Index).SelStart = 0
    txtItem(Index).SelLength = Len(txtItem(Index).Text)
    
End Sub
