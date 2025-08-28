VERSION 5.00
Begin VB.Form frmSearch 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Reference"
   ClientHeight    =   2970
   ClientLeft      =   2010
   ClientTop       =   855
   ClientWidth     =   8265
   Icon            =   "frmSearch.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2970
   ScaleWidth      =   8265
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      Height          =   2175
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   8055
      Begin VB.ComboBox cmbValue 
         Height          =   315
         Index           =   1
         Left            =   4680
         Style           =   2  'Dropdown List
         TabIndex        =   18
         Top             =   1200
         Width           =   3255
      End
      Begin VB.ComboBox cmbValue 
         Height          =   315
         Index           =   2
         Left            =   4680
         Style           =   2  'Dropdown List
         TabIndex        =   17
         Top             =   1680
         Width           =   3255
      End
      Begin VB.ComboBox cmbValue 
         Height          =   315
         Index           =   0
         Left            =   4680
         Style           =   2  'Dropdown List
         TabIndex        =   16
         Top             =   720
         Width           =   3255
      End
      Begin VB.ComboBox cmbCond 
         Height          =   315
         Index           =   2
         Left            =   1320
         Style           =   2  'Dropdown List
         TabIndex        =   15
         Top             =   1680
         Width           =   855
      End
      Begin VB.ComboBox cmbCond 
         Height          =   315
         Index           =   1
         Left            =   1320
         Style           =   2  'Dropdown List
         TabIndex        =   14
         Top             =   1200
         Width           =   855
      End
      Begin VB.OptionButton optRef 
         Caption         =   "Search for Customer"
         Height          =   255
         Index           =   0
         Left            =   1043
         TabIndex        =   13
         Top             =   240
         Value           =   -1  'True
         Width           =   1815
      End
      Begin VB.OptionButton optRef 
         Caption         =   "Search for Supplier"
         Height          =   255
         Index           =   1
         Left            =   3443
         TabIndex        =   12
         Top             =   240
         Width           =   1815
      End
      Begin VB.CheckBox chk 
         Caption         =   "Criteria &3"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   7
         Top             =   1680
         Width           =   1095
      End
      Begin VB.CheckBox chk 
         Caption         =   "Criteria &2"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   4
         Top             =   1200
         Width           =   1095
      End
      Begin VB.CheckBox chk 
         Caption         =   "Criteria &1"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   1
         Top             =   720
         Width           =   1095
      End
      Begin VB.TextBox txtItem 
         Height          =   285
         Index           =   2
         Left            =   4680
         TabIndex        =   9
         Top             =   1680
         Width           =   3255
      End
      Begin VB.TextBox txtItem 
         Height          =   285
         Index           =   1
         Left            =   4680
         TabIndex        =   6
         Top             =   1200
         Width           =   3255
      End
      Begin VB.ComboBox cmb 
         Height          =   315
         Index           =   2
         Left            =   2280
         Style           =   2  'Dropdown List
         TabIndex        =   8
         Top             =   1680
         Width           =   2295
      End
      Begin VB.ComboBox cmb 
         Height          =   315
         Index           =   1
         Left            =   2280
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   1200
         Width           =   2295
      End
      Begin VB.TextBox txtItem 
         Height          =   285
         Index           =   0
         Left            =   4680
         TabIndex        =   3
         Top             =   720
         Width           =   3255
      End
      Begin VB.ComboBox cmb 
         Height          =   315
         Index           =   0
         Left            =   2280
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   720
         Width           =   2295
      End
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "OK"
      Height          =   375
      Index           =   0
      Left            =   1755
      TabIndex        =   10
      Top             =   2400
      Width           =   1215
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Cancel"
      Height          =   375
      Index           =   2
      Left            =   3435
      TabIndex        =   11
      Top             =   2400
      Width           =   1215
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Search"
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
Attribute VB_Name = "frmSearch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' dc-mod #1569 2013-05-30  Add the ability to search by 'Airline Code' in Criteria 1, 2 & 3.

Option Explicit

Dim Loading As Boolean

Private Sub btnsel_Click(Index As Integer)
    flemnu_Click (Index)
End Sub
Private Sub chk_Click(Index As Integer)

    If chk(Index).Value = 1 Then
        cmb(Index).enabled = True
        cmb(Index).ListIndex = 0
        txtItem(Index).enabled = True
        If Index > 0 Then
            cmbCond(Index).enabled = True
        End If
        Call txtItem(Index).SetFocus
    Else
        cmb(Index).enabled = False
        cmb(Index).ListIndex = -1
        txtItem(Index).enabled = False
        If Index > 0 Then
            cmbCond(Index).enabled = False
        End If
    End If
End Sub

Private Sub cmb_Click(Index As Integer)
Dim txtSQL$, defaultTxt

    'pgh 2.12.2005 mod827 - Fill cmbValue boxes if needed
    If optRef(0).Value = True Then
        txtSQL$ = ""
        defaultTxt = ""
    
        Select Case cmb(Index).ListIndex
        Case 1:     'Agency Chain
            txtSQL$ = "select id, description from lookup where id > 0 and type = 'AGENCY CHAIN' order by description"
        
        Case 6:     'Country
            txtSQL$ = "SELECT DISTINCT country_id, RTRIM(country_name) FROM country ORDER by RTRIM(country_name)"
                
        Case 8:     'Customer Type
            txtSQL$ = "select id, description from lookup where id > 0 and type = 'CUSTOMER' order by description"
            
        Case 9:     'Agent Type
            txtSQL$ = "select id, description from lookup where id > 0 and type = 'AGENT TYPE' order by description"
            
        Case 10:     'Agent Sub-Type
            txtSQL$ = "select id, description from lookup where id > 0 and type = 'AGENT SUB TYPE' order by description"
                
        Case 11:     'Customer Market
            txtSQL$ = "select id, description from lookup where id > 0 and type = 'CUSTOMER MARKET' order by description"
            
        Case 12:     'Commission Type
            txtSQL$ = "select id, description from lookup where id > 0 and type = 'COMMISSION TYPE' order by description"
                
        Case 13:     'Default Currency
            txtSQL$ = "SELECT DISTINCT 0, currency_code + ' - ' + description FROM curr ORDER by currency_code + ' - ' + description"
            
        Case 14:     'Agent Status
            txtSQL$ = "select id, description from lookup where id > 0 and type = 'AGENT STATUS' order by description"
                
        Case 15:     'Partner Class
            txtSQL$ = "select id, description from lookup where id > 0 and type = 'PARTNER CLASS' order by description"
            defaultTxt = "NONE"
            
        End Select
        
        If Len(txtSQL$) > 0 Then
            txtItem(Index).Visible = False
            cmbValue(Index).Visible = True
            If Len(defaultTxt) > 0 Then
                Call LoadBox_wText(cmbValue(Index), txtSQL$, 0, defaultTxt)
            Else
                Call LoadBox(cmbValue(Index), txtSQL$, 0)
            End If
        Else
            txtItem(Index).Visible = True
            cmbValue(Index).Visible = False
        End If
        
    End If
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$, searchStr$
Dim i As Integer, j As Integer
Dim critFlag As Boolean
Dim currency_code

    critFlag = False
    Select Case Index
    Case 0:     'Find transaction
        If optRef(0).Value = True Then
            txtSQL$ = "SELECT customer_id, customer_id as id, name, iata_number, customer_code_desc" & _
                ", country, city, agency_status_code_desc FROM customer_view WHERE"
            For i = 0 To 2
                If chk(i).Value = 1 Then
                    'pgh 2.12.2005 mod827 Add extra search criteria
                    Select Case cmb(i).ListIndex
                    Case 0:     'Name
                        If Len(Trim$(txtItem(i).Text)) <= 1 Then
                            MsgBox "You must enter at least two characters.", vbOKOnly, GetAppTitle
                            Exit Sub
                        End If
                        If i > 0 Then
                            If cmbCond(i).ListIndex = 1 Then
                                txtSQL$ = txtSQL$ & " OR"
                            Else
                                txtSQL$ = txtSQL$ & " AND"
                            End If
                        End If
                        txtSQL$ = txtSQL$ & " name LIKE '" & FixQuote(txtItem(i).Text) & "%'"
                        critFlag = True
                    Case 1:     'Agency Chain
                        If i > 0 Then
                            If cmbCond(i).ListIndex = 1 Then
                                txtSQL$ = txtSQL$ & " OR"
                            Else
                                txtSQL$ = txtSQL$ & " AND"
                            End If
                        End If
                        txtSQL$ = txtSQL$ & " agency_chain_code = '" & FixQuote(cmbValue(i).ItemData(cmbValue(i).ListIndex)) & "'"
                        critFlag = True
                    Case 2:     'IATA
                        If Len(Trim$(txtItem(i).Text)) > 0 Then
                            If i > 0 Then
                                If cmbCond(i).ListIndex = 1 Then
                                    txtSQL$ = txtSQL$ & " OR"
                                Else
                                    txtSQL$ = txtSQL$ & " AND"
                                End If
                            End If
                            txtSQL$ = txtSQL$ & " iata_number LIKE '" & FixQuote(txtItem(i).Text) & "%'"
                            critFlag = True
                        End If
                    Case 3:     'State
                        If Len(Trim$(txtItem(i).Text)) > 0 Then
                            If i > 0 Then
                                If cmbCond(i).ListIndex = 1 Then
                                    txtSQL$ = txtSQL$ & " OR"
                                Else
                                    txtSQL$ = txtSQL$ & " AND"
                                End If
                            End If
                            txtSQL$ = txtSQL$ & " state = '" & Trim$(txtItem(i).Text) & "'"
                            critFlag = True
                        End If
                    Case 4:     'Zip
                        If Len(Trim$(txtItem(i).Text)) > 0 Then
                            If i > 0 Then
                                If cmbCond(i).ListIndex = 1 Then
                                    txtSQL$ = txtSQL$ & " OR"
                                Else
                                    txtSQL$ = txtSQL$ & " AND"
                                End If
                            End If
                            txtSQL$ = txtSQL$ & " zip = '" & txtItem(i).Text & "'"
                            critFlag = True
                        End If
                    Case 5:     'City
                        If Len(Trim$(txtItem(i).Text)) <= 1 Then
                            MsgBox "You must enter at least two characters.", vbOKOnly, GetAppTitle
                            Exit Sub
                        End If
                        If i > 0 Then
                            If cmbCond(i).ListIndex = 1 Then
                                txtSQL$ = txtSQL$ & " OR"
                            Else
                                txtSQL$ = txtSQL$ & " AND"
                            End If
                        End If
                        txtSQL$ = txtSQL$ & " city LIKE '" & FixQuote(txtItem(i).Text) & "%'"
                        critFlag = True
                    Case 6:     'Country
                        If i > 0 Then
                            If cmbCond(i).ListIndex = 1 Then
                                txtSQL$ = txtSQL$ & " OR"
                            Else
                                txtSQL$ = txtSQL$ & " AND"
                            End If
                        End If
                        txtSQL$ = txtSQL$ & " country_id = '" & FixQuote(cmbValue(i).ItemData(cmbValue(i).ListIndex)) & "'"
                        critFlag = True
                    Case 7:     'Phone
                        If Len(Trim$(txtItem(i).Text)) > 0 Then
                            If i > 0 Then
                                If cmbCond(i).ListIndex = 1 Then
                                    txtSQL$ = txtSQL$ & " OR"
                                Else
                                    txtSQL$ = txtSQL$ & " AND"
                                End If
                            End If
                            txtSQL$ = txtSQL$ & " phone_1 like '" & FixQuote(txtItem(i).Text) & "%'"
                            critFlag = True
                        End If
                    Case 8:     'Customer Type
                        If i > 0 Then
                            If cmbCond(i).ListIndex = 1 Then
                                txtSQL$ = txtSQL$ & " OR"
                            Else
                                txtSQL$ = txtSQL$ & " AND"
                            End If
                        End If
                        txtSQL$ = txtSQL$ & " customer_code = '" & FixQuote(cmbValue(i).ItemData(cmbValue(i).ListIndex)) & "'"
                        critFlag = True
                    Case 9:     'Agent Type
                        If i > 0 Then
                            If cmbCond(i).ListIndex = 1 Then
                                txtSQL$ = txtSQL$ & " OR"
                            Else
                                txtSQL$ = txtSQL$ & " AND"
                            End If
                        End If
                        txtSQL$ = txtSQL$ & " agency_code = '" & FixQuote(cmbValue(i).ItemData(cmbValue(i).ListIndex)) & "'"
                        critFlag = True
                    Case 10:     'Agent Sub-Type
                        If i > 0 Then
                            If cmbCond(i).ListIndex = 1 Then
                                txtSQL$ = txtSQL$ & " OR"
                            Else
                                txtSQL$ = txtSQL$ & " AND"
                            End If
                        End If
                        txtSQL$ = txtSQL$ & " agency_subtype_code = '" & FixQuote(cmbValue(i).ItemData(cmbValue(i).ListIndex)) & "'"
                        critFlag = True
                    Case 11:     'Customer Market
                        If i > 0 Then
                            If cmbCond(i).ListIndex = 1 Then
                                txtSQL$ = txtSQL$ & " OR"
                            Else
                                txtSQL$ = txtSQL$ & " AND"
                            End If
                        End If
                        txtSQL$ = txtSQL$ & " market_code = '" & FixQuote(cmbValue(i).ItemData(cmbValue(i).ListIndex)) & "'"
                        critFlag = True
                    Case 12:     'Commission Type
                        If i > 0 Then
                            If cmbCond(i).ListIndex = 1 Then
                                txtSQL$ = txtSQL$ & " OR"
                            Else
                                txtSQL$ = txtSQL$ & " AND"
                            End If
                        End If
                        txtSQL$ = txtSQL$ & " commission_code = '" & FixQuote(cmbValue(i).ItemData(cmbValue(i).ListIndex)) & "'"
                        critFlag = True
                    Case 13:     'Default Currency
                        If Trim(cmbValue(i).Text) = "" Then
                            currency_code = ""
                        ElseIf Len(Trim(cmbValue(i).Text)) = 3 Then
                            currency_code = Trim(cmbValue(i).Text)
                        Else
                            currency_code = mId(cmbValue(i).List(cmbValue(i).ListIndex), 1, InStr(1, cmbValue(i).List(cmbValue(i).ListIndex), "-") - 2)
                        End If
                        
                        If i > 0 Then
                            If cmbCond(i).ListIndex = 1 Then
                                txtSQL$ = txtSQL$ & " OR"
                            Else
                                txtSQL$ = txtSQL$ & " AND"
                            End If
                        End If
                        txtSQL$ = txtSQL$ & " currency_code = '" & FixQuote(currency_code) & "'"
                        critFlag = True
                    Case 14:     'Agent Status
                         If i > 0 Then
                            If cmbCond(i).ListIndex = 1 Then
                                txtSQL$ = txtSQL$ & " OR"
                            Else
                                txtSQL$ = txtSQL$ & " AND"
                            End If
                        End If
                        txtSQL$ = txtSQL$ & " agency_status_code = '" & FixQuote(cmbValue(i).ItemData(cmbValue(i).ListIndex)) & "'"
                        critFlag = True
                    Case 15:     'Partner Class
                        If i > 0 Then
                            If cmbCond(i).ListIndex = 1 Then
                                txtSQL$ = txtSQL$ & " OR"
                            Else
                                txtSQL$ = txtSQL$ & " AND"
                            End If
                        End If
                        txtSQL$ = txtSQL$ & " partner_class_apt = '" & FixQuote(cmbValue(i).ItemData(cmbValue(i).ListIndex)) & "'"
                        critFlag = True
                    End Select
                End If
            Next i
        Else
            txtSQL$ = "SELECT supplier_id, supplier_id AS ID, " & _
                "name, city_name FROM supplier_view WHERE ("
            For i = 0 To 2
                If chk(i).Value = 1 Then
                    Select Case cmb(i).ListIndex
                    Case 0:     'Name
                        If Len(Trim$(txtItem(i).Text)) <= 1 Then
                            MsgBox "You must enter at least two characters.", vbOKOnly, GetAppTitle
                            Exit Sub
                        End If
                        If i > 0 Then
                            If cmbCond(i).ListIndex = 1 Then
                                txtSQL$ = txtSQL$ & " OR"
                            Else
                                txtSQL$ = txtSQL$ & ") AND ("
                            End If
                        End If
                        txtSQL$ = txtSQL$ & " name LIKE '" & FixQuote(txtItem(i).Text) & "%'"
                        critFlag = True
                    Case 1:     'City
                        If Len(Trim$(txtItem(i).Text)) > 0 Then
                            If i > 0 Then
                                If cmbCond(i).ListIndex = 1 Then
                                    txtSQL$ = txtSQL$ & " OR"
                                Else
                                    txtSQL$ = txtSQL$ & ") AND ("
                                End If
                            End If
                            txtSQL$ = txtSQL$ & " city_name LIKE '" & FixQuote(txtItem(i).Text) & "%'"
                            critFlag = True
                        End If
                    Case 2:     'Airline Code
                        ' dc-mod #1569
                        If Len(Trim$(txtItem(i).Text)) < 1 Then
                            MsgBox "You must enter at least one characters.", vbOKOnly, GetAppTitle
                            Exit Sub
                        End If
                        If i > 0 Then
                            If cmbCond(i).ListIndex = 1 Then
                                txtSQL$ = txtSQL$ & " OR"
                            Else
                                txtSQL$ = txtSQL$ & ") AND ("
                            End If
                        End If
                        txtSQL$ = txtSQL$ & " al_code LIKE '" & FixQuote(txtItem(i).Text) & "%'"
                        critFlag = True
                    End Select
                End If
            Next i
            txtSQL$ = txtSQL$ & ")"
        End If
        If critFlag = True Then
            btnSel(0).Tag = txtSQL$
        Else
            btnSel(0).Tag = ""
        End If
        'Only allow OK if criteria was selected
        If Len(btnSel(0).Tag) > 0 Then
            gCHANGE = True
            Me.Hide
        End If
    Case 2:     'Cancel
        Unload Me
    End Select
    
End Sub
Private Sub Form_Activate()
Dim i As Integer

    If optRef(0).Value = True Then
        Call optRef_Click(0)
        chk(0).Value = 1
        chk(1).Value = 0
        Call chk_Click(1)
        chk(2).Value = 0
        Call chk_Click(2)
    Else
        Call optRef_Click(1)
        chk(0).Value = 1
        chk(1).Value = 0
        Call chk_Click(1)
        chk(2).Value = 0
        Call chk_Click(2)
    End If
    
    Loading = False
    
End Sub

Private Sub Form_Load()
Dim i As Integer
    Loading = True
    For i = 1 To 2
        cmbCond(i).AddItem "And"
        cmbCond(i).AddItem "Or"
        cmbCond(i).ListIndex = 0
    Next i
End Sub
Private Sub optRef_Click(Index As Integer)
Dim i As Integer, j As Integer
Dim itemArray()

    
    If Index = 0 Then
        ReDim itemArray(15)
        itemArray(0) = "Name"
        itemArray(1) = "Agency Chain"
        itemArray(2) = "IATA #"
        itemArray(3) = "State"
        itemArray(4) = "Zip"
        itemArray(5) = "City"
        itemArray(6) = "Country"
        itemArray(7) = "Phone"
        itemArray(8) = "Customer Type"
        itemArray(9) = "Agent Type"
        itemArray(10) = "Agent Sub-Type"
        itemArray(11) = "Customer Market"
        itemArray(12) = "Commission Type"
        itemArray(13) = "Default Currency"
        itemArray(14) = "Agent Status"
        itemArray(15) = "Partner Class"
        
    Else
        ReDim itemArray(2)
        itemArray(0) = "Name"
        itemArray(1) = "City OR Country"
        'dc-mod #1569
        itemArray(2) = "Airline Code"
        
    End If
    
    For i = 0 To 2
         cmb(i).clear
         
         For j = 0 To UBound(itemArray)
            cmb(i).AddItem itemArray(j)
         Next j
         If chk(i).Value = 1 Then
             cmb(i).ListIndex = 0
             cmb(i).enabled = True
             txtItem(i).enabled = True
         Else
             cmb(i).ListIndex = -1
             cmb(i).enabled = False
             txtItem(i).enabled = False
         End If
         
         'pgh Hide ComboBoxes
         txtItem(i).Visible = True
         cmbValue(i).Visible = False
    Next i
    
End Sub
Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
        flemnu_Click (0)
    End If
End Sub
