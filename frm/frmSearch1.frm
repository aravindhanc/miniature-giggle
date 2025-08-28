VERSION 5.00
Begin VB.Form frmSearch1 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Reference"
   ClientHeight    =   5910
   ClientLeft      =   2010
   ClientTop       =   570
   ClientWidth     =   8790
   Icon            =   "frmSearch1.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5910
   ScaleWidth      =   8790
   ShowInTaskbar   =   0   'False
   Begin VB.ListBox lstCrit 
      Height          =   2400
      Left            =   120
      TabIndex        =   8
      Top             =   3000
      Width           =   8535
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   495
      Left            =   0
      ScaleHeight     =   495
      ScaleWidth      =   8790
      TabIndex        =   11
      Top             =   5415
      Width           =   8790
      Begin VB.CommandButton btnsel 
         Caption         =   "Cancel"
         Height          =   312
         Index           =   1
         Left            =   7080
         TabIndex        =   6
         Top             =   120
         Width           =   1215
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "OK"
         Height          =   312
         Index           =   0
         Left            =   5400
         TabIndex        =   5
         Top             =   120
         Width           =   1215
      End
   End
   Begin VB.Frame fraCriteria 
      Caption         =   "Search Criteria"
      Height          =   2415
      Left            =   120
      TabIndex        =   7
      Top             =   120
      Width           =   8535
      Begin VB.ComboBox cmbSearch3 
         Height          =   315
         Left            =   1200
         TabIndex        =   3
         Text            =   "cmbSearch3"
         Top             =   2040
         Width           =   4575
      End
      Begin VB.ComboBox cmbSearch2 
         Height          =   315
         Left            =   1200
         TabIndex        =   2
         Text            =   "cmbSearch2"
         Top             =   1320
         Width           =   4575
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         DataField       =   "SIC"
         DataSource      =   "DataCtl(0)"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   0
         Left            =   1200
         TabIndex        =   1
         Top             =   600
         Width           =   4545
      End
      Begin VB.CommandButton btnOpt 
         Caption         =   "Add Criteria"
         Height          =   375
         Left            =   7200
         TabIndex        =   4
         Top             =   1920
         Width           =   1215
      End
      Begin VB.ComboBox cmbSearch1 
         Height          =   315
         Left            =   1200
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   240
         Width           =   4575
      End
      Begin VB.Label Lbl 
         Caption         =   "Choose:"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   2
         Left            =   1200
         TabIndex        =   13
         Top             =   1700
         Width           =   4575
      End
      Begin VB.Label Lbl 
         Caption         =   "Choose:"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   1
         Left            =   1200
         TabIndex        =   12
         Top             =   960
         Width           =   4575
      End
      Begin VB.Label Lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Enter Criteria:"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   9
         Top             =   600
         Width           =   975
      End
   End
   Begin VB.Label Lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Selected Criteria:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   6
      Left            =   120
      TabIndex        =   10
      Top             =   2640
      Width           =   1455
   End
   Begin VB.Menu mnu 
      Caption         =   ""
      Visible         =   0   'False
      Begin VB.Menu mnu1 
         Caption         =   "Remove Search Criteria"
      End
   End
End
Attribute VB_Name = "frmSearch1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading     As Boolean
Dim txtSQL As String

Private Sub btnopt_Click()
    If Me.Tag = "C" Then    'Contract
        Select Case cmbSearch1.ListIndex
            Case 0: 'Contract Name
                If Trim(txtItem(0).Text) = "" Then
                    Call MsgBox("Please enter Contract Name.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
                lstCrit.AddItem "description LIKE '" & FixQuote(txtItem(0).Text) & "%'"
            Case 1: 'Contract Type
                If cmbSearch2.ListIndex < 0 Or cmbSearch3.ListIndex < 0 Then
                    Call MsgBox("Invalid search criteria.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
                lstCrit.AddItem "supplier_code = " & cmbSearch2.ItemData(cmbSearch2.ListIndex) & " {" & Trim(cmbSearch2.Text) & "}"
                
                If cmbSearch3.ItemData(cmbSearch3.ListIndex) > 0 Then
                    Select Case cmbSearch2.ItemData(cmbSearch2.ListIndex)
                    Case 1: 'Hotel
                        lstCrit.AddItem "contract_id IN (SELECT DISTINCT contract_id from dbo.contract_detail WHERE room_type_id = " & cmbSearch3.ItemData(cmbSearch3.ListIndex) & ")" & " {" & Trim(cmbSearch3.Text) & "}"
                    Case 2: 'Transfer
                        lstCrit.AddItem "contract_id IN (SELECT DISTINCT contract_id from dbo.contract_detail WHERE room_type_id = " & cmbSearch3.ItemData(cmbSearch3.ListIndex) & ")" & " {" & Trim(cmbSearch3.Text) & "}"
                    Case 3: 'Guide
                        lstCrit.AddItem "contract_id IN (SELECT DISTINCT contract_id from dbo.contract_detail WHERE room_type_id = " & cmbSearch3.ItemData(cmbSearch3.ListIndex) & ")" & " {" & Trim(cmbSearch3.Text) & "}"
                    Case 4: 'Coach
                        lstCrit.AddItem "contract_id IN (SELECT DISTINCT contract_id from dbo.contract_detail WHERE room_type_id = " & cmbSearch3.ItemData(cmbSearch3.ListIndex) & ")" & " {" & Trim(cmbSearch3.Text) & "}"
                    Case 5: 'Miscellaneous
                        lstCrit.AddItem "contract_id IN (SELECT DISTINCT contract_id from dbo.contract_detail WHERE room_type_id = " & cmbSearch3.ItemData(cmbSearch3.ListIndex) & ")" & " {" & Trim(cmbSearch3.Text) & "}"
                    Case 10:    'Cruise
                        lstCrit.AddItem "contract_id IN (SELECT DISTINCT contract_id from dbo.contract_detail WHERE room_type_id = " & cmbSearch3.ItemData(cmbSearch3.ListIndex) & ")" & " {" & Trim(cmbSearch3.Text) & "}"
                    Case 12:    'Rail
                        lstCrit.AddItem "contract_id IN (SELECT DISTINCT contract_id from dbo.contract_detail WHERE room_type_id = " & cmbSearch3.ItemData(cmbSearch3.ListIndex) & ")" & " {" & Trim(cmbSearch3.Text) & "}"
                    Case Else:
                        'Do Nothing
                    End Select
                End If
            Case 2: 'Country
                If cmbSearch2.ListIndex < 0 Then
                    Call MsgBox("Invalid search citeria.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
                lstCrit.AddItem "country_id = " & cmbSearch2.ItemData(cmbSearch2.ListIndex) & " {" & Trim(cmbSearch2.Text) & "}"
            Case 3: 'City
                If cmbSearch2.ListIndex < 0 Then
                    Call MsgBox("Invalid search criteria.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
                lstCrit.AddItem "city_id = " & cmbSearch2.ItemData(cmbSearch2.ListIndex) & " {" & Trim(cmbSearch2.Text) & "}"
            Case 4: 'Supplier Name
                If Trim(txtItem(0).Text) = "" Then
                    Call MsgBox("Please enter Supplier Name.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
                lstCrit.AddItem "contract_id IN (SELECT DISTINCT contract_id from dbo.contract_detail_view1 WHERE name LIKE '" & FixQuote(txtItem(0).Text) & "%')"
            Case 5: 'Supplier Id
                If Trim(txtItem(0).Text) = "" Then
                    Call MsgBox("Please enter Supplier Id.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
                If Not IsNumeric(txtItem(0).Text) Then
                    Call MsgBox("Please enter a number.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
                lstCrit.AddItem "contract_id IN (SELECT DISTINCT contract_id from dbo.contract_detail WHERE supplier_id = " & Val(txtItem(0).Text) & ")"
            Case 6: 'Office/Department
                If cmbSearch2.ListIndex < 0 Or cmbSearch3.ListIndex < 0 Then
                    Call MsgBox("Invalid search criteria.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
                
                lstCrit.AddItem "office_id = " & cmbSearch2.ItemData(cmbSearch2.ListIndex) & " {" & Trim(cmbSearch2.Text) & "}"
                
                If cmbSearch3.ItemData(cmbSearch3.ListIndex) > 0 Then
                    lstCrit.AddItem "department_id = " & cmbSearch3.ItemData(cmbSearch3.ListIndex) & " {" & Trim(cmbSearch3.Text) & "}"
                End If
                
        End Select
    Else    'Package
        Select Case cmbSearch1.ListIndex
            Case 0: 'Package Code/Name
                If Trim(txtItem(0).Text) = "" Then
                    Call MsgBox("Please enter Package Code/Name.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
                lstCrit.AddItem "pckg_description LIKE '" & FixQuote(txtItem(0).Text) & "%'"
            Case 1: 'Brand
                If cmbSearch2.ListIndex < 0 Then
                    Call MsgBox("Invalid search criteria.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
                lstCrit.AddItem "brand_id = " & cmbSearch2.ItemData(cmbSearch2.ListIndex) & " {" & Trim(cmbSearch2.Text) & "}"
            Case 2: 'Package Type
                If cmbSearch2.ListIndex < 0 Then
                    Call MsgBox("Invalid search criteria.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
                lstCrit.AddItem "pckg_type = " & cmbSearch2.ItemData(cmbSearch2.ListIndex) & " {" & Trim(cmbSearch2.Text) & "}"
            Case 3: 'Tour Market
                If cmbSearch2.ListIndex < 0 Then
                    Call MsgBox("Invalid search criteria.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
                lstCrit.AddItem "tour_market_id = " & cmbSearch2.ItemData(cmbSearch2.ListIndex) & " {" & Trim(cmbSearch2.Text) & "}"
            Case 4: 'Tour Class
                If cmbSearch2.ListIndex < 0 Then
                    Call MsgBox("Invalid search criteria.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
                lstCrit.AddItem "tour_classification_id = " & cmbSearch2.ItemData(cmbSearch2.ListIndex) & " {" & Trim(cmbSearch2.Text) & "}"
        End Select
    End If
End Sub
Private Sub btnsel_Click(Index As Integer)
Dim searchStr$
Dim i As Integer

    Select Case Index
    Case 0:     'Find transaction
        If lstCrit.ListCount <= 0 Then
            Call btnopt_Click   'If user hasn't entered anything into the criteria then try do it for them
            If lstCrit.ListCount <= 0 Then  'If still nothing selected then there must be an error.
                Call MsgBox("No Criteria Selected", vbCritical)
                Exit Sub
            End If
        End If
        searchStr = ""
        For i = 0 To lstCrit.ListCount - 1
            If i = 0 Then
                If InStr(lstCrit.List(i), "{") > 0 Then
                    searchStr$ = Left$(lstCrit.List(i), InStr(lstCrit.List(i), "{") - 1)
                Else
                    searchStr$ = lstCrit.List(i)
                End If
            Else
                If InStr(lstCrit.List(i), "{") > 0 Then
                    searchStr$ = searchStr$ & " AND " & Left$(lstCrit.List(i), InStr(lstCrit.List(i), "{") - 2)
                Else
                    searchStr$ = searchStr$ & " AND " & lstCrit.List(i)
                End If
            End If
        Next i
        
        Me.Tag = searchStr$
        Me.Hide
    Case 1:     'Cancel
        Unload Me
    End Select

End Sub

Private Sub cmbSearch1_Click()

    If Loading Then Exit Sub

    If Me.Tag = "C" Then    'Contract
        If cmbSearch1.ListIndex = 0 Then   'Contract Name
            lbl(0).Visible = True
            txtItem(0).Visible = True
            lbl(1).Visible = False
            cmbSearch2.Visible = False
            lbl(2).Visible = False
            cmbSearch3.Visible = False
        ElseIf cmbSearch1.ListIndex = 1 Then   'Contract Type
            lbl(0).Visible = False
            txtItem(0).Visible = False
            lbl(1).Caption = "Select Contract Type"
            lbl(1).Visible = True
            cmbSearch2.Visible = True
            lbl(2).Visible = True
            cmbSearch3.Visible = True
            txtSQL = "SELECT id, description FROM dbo.lookup WHERE type = 'CONTRACT TYPE' AND id NOT IN (0, 3, 6, 9, 11) order by description"
            Call LoadBox(cmbSearch2, txtSQL, 0)
            Select Case cmbSearch2.ItemData(cmbSearch2.ListIndex)
            Case 1: 'Hotel
                txtSQL = "SELECT id, description FROM dbo.lookup WHERE type = 'HOTEL CATEGORY' AND id > 0 order by description"
                Call LoadBox_wText(cmbSearch3, txtSQL, 0, vALL)
            Case 2: 'Transfer
                txtSQL = "SELECT id, description FROM dbo.lookup WHERE type = 'TRANSFER CATEGORY' AND id > 0 order by description"
                Call LoadBox_wText(cmbSearch3, txtSQL, 0, vALL)
            Case 3: 'Guide
                txtSQL = "SELECT id, description FROM dbo.lookup WHERE type = 'GUIDE CATEGORY' AND id > 0 order by description"
                Call LoadBox_wText(cmbSearch3, txtSQL, 0, vALL)
            Case 4: 'Coach
                txtSQL = "SELECT id, description FROM dbo.lookup WHERE type = 'BUS CATEGORY' AND id > 0 order by description"
                Call LoadBox_wText(cmbSearch3, txtSQL, 0, vALL)
            Case 5: 'Miscellaneous
                txtSQL = "SELECT id, description FROM dbo.lookup WHERE type = 'MISC CATEGORY' AND id > 0 order by description"
                Call LoadBox_wText(cmbSearch3, txtSQL, 0, vALL)
            Case 10:    'Cruise
                txtSQL = "SELECT id, description FROM dbo.lookup WHERE type = 'CRUISE CATEGORY' AND id > 0 order by description"
                Call LoadBox_wText(cmbSearch3, txtSQL, 0, vALL)
            Case 12:    'Rail
                txtSQL = "SELECT id, description FROM dbo.lookup WHERE type = 'RAIL CATEGORY' AND id > 0 order by description"
                Call LoadBox_wText(cmbSearch3, txtSQL, 0, vALL)
            Case Else:
                cmbSearch3.clear
                cmbSearch3.AddItem "[All]", 0
            End Select
            
            cmbSearch3.ListIndex = 0
        ElseIf cmbSearch1.ListIndex = 2 Then   'Country
            lbl(0).Visible = False
            txtItem(0).Visible = False
            lbl(1).Caption = "Select Country"
            lbl(1).Visible = True
            cmbSearch2.Visible = True
            cmbSearch2.clear
            lbl(2).Visible = False
            cmbSearch3.Visible = False
        ElseIf cmbSearch1.ListIndex = 3 Then   'City
            lbl(0).Visible = False
            txtItem(0).Visible = False
            lbl(1).Caption = "Select City"
            lbl(1).Visible = True
            cmbSearch2.Visible = True
            cmbSearch2.clear
            lbl(2).Visible = False
            cmbSearch3.Visible = False
        ElseIf cmbSearch1.ListIndex = 4 Then   'Supplier Name
            lbl(0).Visible = True
            txtItem(0).Visible = True
            lbl(1).Visible = False
            cmbSearch2.Visible = False
            lbl(2).Visible = False
            cmbSearch3.Visible = False
        ElseIf cmbSearch1.ListIndex = 5 Then   'Supplier Id
            lbl(0).Visible = True
            txtItem(0).Visible = True
            lbl(1).Visible = False
            cmbSearch2.Visible = False
            lbl(2).Visible = False
            cmbSearch3.Visible = False
        ElseIf cmbSearch1.ListIndex = 6 Then   'Office/Dept
            lbl(0).Visible = False
            txtItem(0).Visible = False
            lbl(1).Caption = "Select Office"
            lbl(1).Visible = True
            cmbSearch2.Visible = True
            lbl(2).Visible = True
            cmbSearch3.Visible = True
            txtSQL = "SELECT office_id, office_name FROM dbo.office order by office_name"
            Call LoadBox(cmbSearch2, txtSQL, 0)
        End If
    Else    'Package
        If cmbSearch1.ListIndex = 0 Then   'Package Code/Name
            lbl(0).Visible = True
            txtItem(0).Visible = True
            lbl(1).Visible = False
            cmbSearch2.Visible = False
            lbl(2).Visible = False
            cmbSearch3.Visible = False
        ElseIf cmbSearch1.ListIndex = 1 Then   'Brand
            lbl(0).Visible = False
            txtItem(0).Visible = False
            lbl(1).Caption = "Select Brand"
            lbl(1).Visible = True
            cmbSearch2.Visible = True
            txtSQL = "SELECT id, description FROM dbo.lookup WHERE type = 'BRAND TYPE' AND id > 0 order by description"
            Call LoadBox(cmbSearch2, txtSQL, 0)
            lbl(2).Visible = False
            cmbSearch3.Visible = False
        ElseIf cmbSearch1.ListIndex = 2 Then   'Package Type
            lbl(0).Visible = False
            txtItem(0).Visible = False
            lbl(1).Caption = "Select Package Type"
            lbl(1).Visible = True
            cmbSearch2.Visible = True
            txtSQL = "SELECT id, description FROM dbo.lookup WHERE type = 'PACKAGE TYPE' AND id > 0 order by description"
            Call LoadBox(cmbSearch2, txtSQL, 0)
            lbl(2).Visible = False
            cmbSearch3.Visible = False
        ElseIf cmbSearch1.ListIndex = 3 Then   'Tour Market
            lbl(0).Visible = False
            txtItem(0).Visible = False
            lbl(1).Caption = "Select Tour Market"
            lbl(1).Visible = True
            cmbSearch2.Visible = True
            txtSQL = "SELECT id, description FROM dbo.lookup WHERE type = 'TOUR MARKET TYPE' AND id > 0 order by description"
            Call LoadBox(cmbSearch2, txtSQL, 0)
            lbl(2).Visible = False
            cmbSearch3.Visible = False
        ElseIf cmbSearch1.ListIndex = 4 Then   'Tour Class
            lbl(0).Visible = False
            txtItem(0).Visible = False
            lbl(1).Caption = "Select Tour Class"
            lbl(1).Visible = True
            cmbSearch2.Visible = True
            txtSQL = "SELECT id, description FROM dbo.lookup WHERE type = 'TOUR CLASSIFICATION TYPE' AND id > 0 order by description"
            Call LoadBox(cmbSearch2, txtSQL, 0)
            lbl(2).Visible = False
            cmbSearch3.Visible = False
        End If
    End If
    
End Sub

Private Sub cmbSearch2_Click()

    If Loading Then Exit Sub
    
    If Me.Tag = "C" Then    'Contract
        If cmbSearch1.ListIndex = 6 Then
            lbl(2).Caption = "Select Department"
            txtSQL = "SELECT department_id, department FROM dbo.department WHERE office_id = " & cmbSearch2.ItemData(cmbSearch2.ListIndex) & " order by department"
            Call LoadBox_wText(cmbSearch3, txtSQL, 0, vALL)
        Else
            Select Case cmbSearch2.ItemData(cmbSearch2.ListIndex)
            Case 1: 'Hotel
                lbl(2).Caption = "Select Hotel Category"
                txtSQL = "SELECT id, description FROM dbo.lookup WHERE type = 'HOTEL CATEGORY' AND id > 0 order by description"
                Call LoadBox_wText(cmbSearch3, txtSQL, 0, vALL)
            Case 2: 'Transfer
                lbl(2).Caption = "Select Transfer Category"
                txtSQL = "SELECT id, description FROM dbo.lookup WHERE type = 'TRANSFER CATEGORY' AND id > 0 order by description"
                Call LoadBox_wText(cmbSearch3, txtSQL, 0, vALL)
            Case 3: 'Guide
                lbl(2).Caption = "Select Guide Category"
                txtSQL = "SELECT id, description FROM dbo.lookup WHERE type = 'GUIDE CATEGORY' AND id > 0 order by description"
                Call LoadBox_wText(cmbSearch3, txtSQL, 0, vALL)
            Case 4: 'Coach
                lbl(2).Caption = "Select Coach Category"
                txtSQL = "SELECT id, description FROM dbo.lookup WHERE type = 'BUS CATEGORY' AND id > 0 order by description"
                Call LoadBox_wText(cmbSearch3, txtSQL, 0, vALL)
            Case 5: 'Miscellaneous
                lbl(2).Caption = "Select Miscellaneous Category"
                txtSQL = "SELECT id, description FROM dbo.lookup WHERE type = 'MISC CATEGORY' AND id > 0 order by description"
                Call LoadBox_wText(cmbSearch3, txtSQL, 0, vALL)
            Case 10:    'Cruise
                lbl(2).Caption = "Select Cruise Category"
                txtSQL = "SELECT id, description FROM dbo.lookup WHERE type = 'CRUISE CATEGORY' AND id > 0 order by description"
                Call LoadBox_wText(cmbSearch3, txtSQL, 0, vALL)
            Case 12:    'Rail
                lbl(2).Caption = "Select Rail Category"
                txtSQL = "SELECT id, description FROM dbo.lookup WHERE type = 'RAIL CATEGORY' AND id > 0 order by description"
                Call LoadBox_wText(cmbSearch3, txtSQL, 0, vALL)
            Case Else:
                lbl(2).Caption = "Select Category"
                cmbSearch3.clear
                cmbSearch3.AddItem "[All]", 0
                cmbSearch3.ListIndex = 0
            End Select
        End If
    Else    'Package
        'Do Nothing
    End If
    
End Sub

Private Sub cmbSearch2_KeyPress(KeyAscii As Integer)
    
    If Loading Then Exit Sub
    
    If Me.Tag = "C" Then    'Contract
        If cmbSearch1.ListIndex = 1 Then    'Contract Type
            If KeyAscii = 13 Then
                If cmbSearch2.ListIndex >= 0 Then Exit Sub
                If Len(Trim$(cmbSearch2.Text)) <= 0 Then Exit Sub
                txtSQL = "SELECT id, description FROM dbo.lookup WHERE type = '" & Trim$(cmbSearch2.Text) & "' AND id > 0 order by description"
                Call LoadBox_wText(cmbSearch3, txtSQL, 0, vALL)
            End If
        ElseIf cmbSearch1.ListIndex = 2 Then    'Country
            If KeyAscii = 13 Then
                If cmbSearch2.ListIndex >= 0 Then Exit Sub
                If Len(Trim$(cmbSearch2.Text)) <= 0 Then Exit Sub
                txtSQL = "select country_id, country_name from dbo.country WHERE country_name like '" & FixQuote(Trim$(cmbSearch2.Text)) & "%' order by country_name"
                Call LoadBox(cmbSearch2, txtSQL, 0)
            End If
        ElseIf cmbSearch1.ListIndex = 3 Then    'City
            If KeyAscii = 13 Then
                If cmbSearch2.ListIndex >= 0 Then Exit Sub
                If Len(Trim$(cmbSearch2.Text)) <= 0 Then Exit Sub
                txtSQL = "select city_id, city_name from dbo.city WHERE city_name like '" & FixQuote(Trim$(cmbSearch2.Text)) & "%' order by city_name"
                Call LoadBox(cmbSearch2, txtSQL, 0)
            End If
        End If
    Else    'Package
        'Do Nothing
    End If
End Sub

Private Sub cmbSearch2_LostFocus()
    
    If Loading Then Exit Sub
    
    If Me.Tag = "C" Then    'Contract
        If cmbSearch1.ListIndex = 2 Then    'Country
            If cmbSearch2.ListIndex >= 0 Then Exit Sub
            If Len(Trim$(cmbSearch2.Text)) <= 0 Then Exit Sub
            txtSQL = "select country_id, country_name from dbo.country WHERE country_name like '" & FixQuote(Trim$(cmbSearch2.Text)) & "%' order by country_name"
            Call LoadBox(cmbSearch2, txtSQL, 0)
        ElseIf cmbSearch1.ListIndex = 3 Then    'City
            If cmbSearch2.ListIndex >= 0 Then Exit Sub
            If Len(Trim$(cmbSearch2.Text)) <= 0 Then Exit Sub
            txtSQL = "select city_id, city_name from dbo.city WHERE city_name like '" & FixQuote(Trim$(cmbSearch2.Text)) & "%' order by city_name"
            Call LoadBox(cmbSearch2, txtSQL, 0)
        End If
    Else    'Package
        'Do Nothing
    End If
End Sub

Private Sub Form_Activate()
Dim osp         As VB6MousePointer

    osp = GetMousePointer
    SetMousePointer vb6Hourglass

    lbl(0).Visible = True
    txtItem(0).Visible = True
    lbl(1).Visible = False
    cmbSearch2.Visible = False
    lbl(2).Visible = False
    cmbSearch3.Visible = False

    If Me.Tag = "C" Then    'Contract
        cmbSearch1.AddItem "Contract Name", 0
        cmbSearch1.AddItem "Contract Type", 1
        cmbSearch1.AddItem "Country", 2
        cmbSearch1.AddItem "City", 3
        cmbSearch1.AddItem "Supplier Name", 4
        cmbSearch1.AddItem "Supplier Id", 5
        cmbSearch1.AddItem "Office/Department", 6
    Else    'Package
        cmbSearch1.AddItem "Package Code/Name", 0
        cmbSearch1.AddItem "Brand", 1
        cmbSearch1.AddItem "Package Type", 2
        cmbSearch1.AddItem "Tour Market", 3
        cmbSearch1.AddItem "Tour Class", 4
    End If
    
    cmbSearch1.ListIndex = 0
    txtItem(0).SetFocus
    Loading = False
    
    SetMousePointer osp
    
End Sub
Private Sub Form_Load()
    Loading = True
End Sub
Private Sub lstCrit_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = vbRightButton Then
        PopupMenu mnu
    End If
End Sub
Private Sub mnu1_Click()
    If lstCrit.ListIndex > -1 Then
        lstCrit.RemoveItem lstCrit.ListIndex
    End If
End Sub
Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
        btnopt_Click
    End If
End Sub
