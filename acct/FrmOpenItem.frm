VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmOpenItem 
   Caption         =   "Open Payables/Aged Payables"
   ClientHeight    =   7890
   ClientLeft      =   1920
   ClientTop       =   735
   ClientWidth     =   7785
   ClipControls    =   0   'False
   ForeColor       =   &H80000008&
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7890
   ScaleWidth      =   7785
   Tag             =   "Company"
   Begin VB.Frame fra 
      Caption         =   "Statement Type :"
      Height          =   615
      Index           =   2
      Left            =   1440
      TabIndex        =   31
      Top             =   120
      Width           =   5295
      Begin VB.OptionButton optStatementType 
         Caption         =   "Bill To Statement"
         Height          =   255
         Index           =   1
         Left            =   2640
         TabIndex        =   33
         Top             =   240
         Width           =   1695
      End
      Begin VB.OptionButton optStatementType 
         Caption         =   "Default Statement"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   32
         Top             =   240
         Value           =   -1  'True
         Width           =   1815
      End
   End
   Begin VB.CheckBox chk1 
      Caption         =   "Use As of Date"
      Height          =   375
      Left            =   3480
      TabIndex        =   12
      Top             =   6240
      Value           =   1  'Checked
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.Frame fme 
      Caption         =   "Outstanding Balances Only :"
      Height          =   615
      Left            =   5160
      TabIndex        =   28
      Top             =   6600
      Visible         =   0   'False
      Width           =   2415
      Begin VB.OptionButton optBal 
         Caption         =   "No"
         Height          =   195
         Index           =   1
         Left            =   1320
         TabIndex        =   17
         Top             =   270
         Width           =   735
      End
      Begin VB.OptionButton optBal 
         Caption         =   "Yes"
         Height          =   195
         Index           =   0
         Left            =   360
         TabIndex        =   16
         Top             =   270
         Value           =   -1  'True
         Width           =   735
      End
   End
   Begin VB.ComboBox cmbCur 
      Height          =   315
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   3360
      Width           =   5055
   End
   Begin VB.ListBox lstJour 
      Height          =   1410
      Left            =   1440
      Style           =   1  'Checkbox
      TabIndex        =   1
      Top             =   1200
      Width           =   6135
   End
   Begin VB.ComboBox cmbComp 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   840
      Width           =   5295
   End
   Begin VB.ComboBox cmbCustMarket 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   3000
      Width           =   6135
   End
   Begin VB.Frame fra 
      Caption         =   "Suppliers"
      Height          =   1215
      Index           =   1
      Left            =   240
      TabIndex        =   24
      Top             =   4920
      Width           =   7335
      Begin VB.CommandButton btnopt 
         Caption         =   "Re&move"
         Height          =   255
         Index           =   3
         Left            =   6240
         TabIndex        =   10
         Top             =   720
         Width           =   975
      End
      Begin VB.CommandButton btnopt 
         Caption         =   "&Add"
         Height          =   255
         Index           =   2
         Left            =   6240
         TabIndex        =   9
         Top             =   360
         Width           =   975
      End
      Begin VB.ListBox lstSupp 
         Height          =   840
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Width           =   6015
      End
   End
   Begin VB.Frame fra 
      Caption         =   "Customers"
      Height          =   1215
      Index           =   0
      Left            =   240
      TabIndex        =   23
      Top             =   3720
      Width           =   7335
      Begin VB.ListBox lstCust 
         Height          =   840
         Left            =   120
         TabIndex        =   5
         Top             =   240
         Width           =   6015
      End
      Begin VB.CommandButton btnopt 
         Caption         =   "&Add"
         Height          =   255
         Index           =   0
         Left            =   6240
         TabIndex        =   6
         Top             =   360
         Width           =   975
      End
      Begin VB.CommandButton btnopt 
         Caption         =   "Re&move"
         Height          =   255
         Index           =   1
         Left            =   6240
         TabIndex        =   7
         Top             =   720
         Width           =   975
      End
   End
   Begin VB.CheckBox chk 
      Caption         =   "Include Detail"
      Height          =   375
      Left            =   5280
      TabIndex        =   15
      Top             =   6240
      Visible         =   0   'False
      Width           =   1455
   End
   Begin MSComCtl2.DTPicker dtPick 
      Height          =   315
      Left            =   1560
      TabIndex        =   11
      Top             =   6240
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   556
      _Version        =   393216
      CustomFormat    =   "d MMM yyyy"
      Format          =   81526787
      CurrentDate     =   36942
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "&Exit"
      Height          =   375
      Index           =   1
      Left            =   5520
      TabIndex        =   19
      Top             =   7440
      Width           =   1215
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "&Run Report"
      Height          =   375
      Index           =   0
      Left            =   1080
      TabIndex        =   18
      Top             =   7440
      Width           =   1215
   End
   Begin VB.ComboBox cmbJType 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   2640
      Width           =   6135
   End
   Begin MSComCtl2.DTPicker dtDbtDate 
      Height          =   315
      Index           =   0
      Left            =   1560
      TabIndex        =   13
      Top             =   6600
      Visible         =   0   'False
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   556
      _Version        =   393216
      CustomFormat    =   "d MMM yyyy"
      Format          =   81526787
      CurrentDate     =   36942
   End
   Begin MSComCtl2.DTPicker dtDbtDate 
      Height          =   315
      Index           =   1
      Left            =   1560
      TabIndex        =   14
      Top             =   6960
      Visible         =   0   'False
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   556
      _Version        =   393216
      CustomFormat    =   "d MMM yyyy"
      Format          =   81526787
      CurrentDate     =   36942
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "&To Date :"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   7
      Left            =   480
      TabIndex        =   30
      Top             =   6960
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "&From Date :"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   6
      Left            =   480
      TabIndex        =   29
      Top             =   6600
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Currency:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   4
      Left            =   480
      TabIndex        =   27
      Top             =   3360
      Width           =   855
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "&Company:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   600
      TabIndex        =   26
      Top             =   840
      Width           =   735
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Customer Market:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   3
      Left            =   0
      TabIndex        =   25
      Top             =   3000
      Width           =   1335
   End
   Begin VB.Line Line4 
      BorderColor     =   &H00FFFFFF&
      X1              =   240
      X2              =   7680
      Y1              =   7320
      Y2              =   7320
   End
   Begin VB.Line Line3 
      BorderColor     =   &H00808080&
      X1              =   240
      X2              =   7680
      Y1              =   7320
      Y2              =   7320
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Journal &Type:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   5
      Left            =   360
      TabIndex        =   21
      Top             =   2640
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "&As of Date:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   480
      TabIndex        =   22
      Top             =   6270
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "&Journal:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   600
      TabIndex        =   20
      Top             =   1200
      Width           =   735
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   0
      X2              =   9360
      Y1              =   12
      Y2              =   12
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   9360
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Run Report"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Exit"
         Index           =   1
      End
   End
End
Attribute VB_Name = "frmOpenItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.

Dim Loading As Boolean
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub btnopt_Click(Index As Integer)
Dim txtSQL$, searchStr$

    Select Case Index
    Case 0:     'Add customer report item
        
        LoadVBForm frmFindRef
        gCHANGE = False
        frmFindRef.optRef(0).Value = True
        frmFindRef.optRef(1).enabled = False
        frmFindRef.Show vbModal
        If gCHANGE = True Then
''            lstCust.AddItem frmFindRef.grdList.TextMatrix(frmFindRef.grdList.Row, 2)
            lstCust.AddItem Trim(frmFindRef.txtItem(0).Text)
            lstCust.ItemData(lstCust.NewIndex) = Val(frmFindRef.Tag)
            Unload frmFindRef
            Set frmFindRef = Nothing
        End If
    
    Case 1:     'Remove customer report item
        If lstCust.ListIndex < 0 Then Exit Sub
        If lstCust.ListCount = 1 Then
            lstCust.clear
        Else
            lstCust.RemoveItem (lstCust.ListIndex)
            lstCust.ListIndex = 0
        End If
    Case 2:     'Add supplier report item
        
        LoadVBForm frmFindRef
        gCHANGE = False
        frmFindRef.optRef(1).Value = True
        frmFindRef.optRef(0).enabled = False
        frmFindRef.Show vbModal
        If gCHANGE = True Then
''            lstSupp.AddItem frmFindRef.grdList.TextMatrix(frmFindRef.grdList.Row, 2)
            lstSupp.AddItem Trim(frmFindRef.txtItem(0).Text)
            lstSupp.ItemData(lstSupp.NewIndex) = Val(frmFindRef.Tag)
            Unload frmFindRef
            Set frmFindRef = Nothing
        End If
    
    Case 3:     'Remove supplier report item
        If lstSupp.ListIndex < 0 Then Exit Sub
        If lstSupp.ListCount = 1 Then
            lstSupp.clear
        Else
            lstSupp.RemoveItem (lstSupp.ListIndex)
            lstSupp.ListIndex = 0
        End If
    End Select

End Sub

Private Sub chk_Click()
'If chk.Value = vbChecked Then
'    fme.Visible = False
'Else
'    fme.Visible = True
'End If
End Sub

Private Sub chk1_Click()
    If chk1.Value = vbChecked Then
        DTPick.enabled = True
        dtDbtDate(0).enabled = False
        dtDbtDate(1).enabled = False
    Else
        DTPick.enabled = False
        dtDbtDate(0).enabled = True
        dtDbtDate(1).enabled = True
    End If
End Sub

Private Sub cmbComp_Click()
Dim txtSQL$

    If Loading Then Exit Sub
    
    If cmbComp.ListIndex > -1 Then
        Select Case Me.Tag
        Case "P", "P1", "P2", "P3": 'payable open item
            txtSQL$ = "SELECT 0, journal_code + '-' + description FROM journal WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND type = 'P' ORDER by journal_code"
        Case "R", "R1", "R3", "R2", "DS":
            txtSQL$ = "SELECT 0, journal_code + '-' + description FROM journal WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND type = 'R' AND open_sw = '1' ORDER by journal_code"
        Case "D":
            txtSQL$ = "SELECT 0, journal_code + '-' + description FROM journal WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND type = 'P' ORDER by journal_code"
        End Select
        Call LoadBox_wText(lstJour, txtSQL, 0, vALL)
        lstJour.Selected(0) = True
    End If


End Sub


Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub lstJour_Click()
Dim txtSQL$
Dim i As Integer
    
    'Select/Deselect appropriate journals
    'If user selects "All" then remove selection of other items in the list
    If lstJour.ListIndex = 0 Then
        For i = 1 To lstJour.ListCount - 1
            lstJour.Selected(i) = False
        Next i
        'Journal Type must be changed to "All"
        cmbJType.clear
        cmbJType.AddItem vALL
        cmbJType.ItemData(cmbJType.NewIndex) = 1
        cmbJType.ListIndex = 0
        cmbJType.enabled = False
    Else    'If user selects something other than "All"
        lstJour.Selected(0) = False
        'If more than one item in the list is selected
        If lstJour.selCount > 1 Then
            'Journal Type must be changed to "All"
            cmbJType.clear
            cmbJType.AddItem vALL
            cmbJType.ItemData(cmbJType.NewIndex) = 1
            cmbJType.ListIndex = 0
            cmbJType.enabled = False
        'If no items in the list are selected
        ElseIf lstJour.selCount = 0 Then
            cmbJType.clear
            cmbJType.AddItem vALL
            cmbJType.ItemData(cmbJType.NewIndex) = 1
            cmbJType.ListIndex = 0
            cmbJType.enabled = False
        'If only one item in the list is selected
        Else
            'Determine which item in the list is selected
            For i = 1 To lstJour.ListCount - 1
                If lstJour.Selected(i) = True Then
                    Exit For
                End If
            Next i
            'Load Journal Types (if only one journal code is selected)
            txtSQL$ = "SELECT 0, journal_type + '-' + description FROM journal_type WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND journal_code = '" & Left(lstJour.List(i), (InStr(lstJour.List(i), "-")) - 1) & "'"
            Call LoadBox_wText(cmbJType, txtSQL, 0, vALL)
            cmbJType.enabled = True
        End If
    End If
    
End Sub

Private Sub cmdMain_Click(Index As Integer)

    Call flemnu_Click(Index)

End Sub

Private Sub flemnu_Click(Index As Integer)
Dim frmTxt$, frmtxt2$
Dim txtSupp$
Dim txtCust$
Dim cust_parameter$
Dim supp_parameter$
Dim stDate As String
Dim endDate As String
Dim i As Integer
Dim jour As String
Dim frmGrpTxt$
Dim sort() As String
Dim rptName As String
Dim rptTitle As String
Dim param() As String
Dim subfrmTxt() As String
    
    jour = ""
    frmTxt = ""
    Select Case Index
    Case 0:   'print
        If lstJour.Visible = True Then
            If lstJour.selCount <= 0 Then
                Call MsgBox("Please select journal(s)", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
        End If
        
        If Me.Tag = "DS" Then 'Debtors Statement
            If optStatementType(1).Value = True Then
                If lstCust.ListCount < 1 Or lstCust.ListCount > 1 Then
                    Call MsgBox("Please select ONLY one customer.", vbOKOnly, GetAppTitle)
                    Exit Sub
                End If
            End If
        End If
        
        If Me.Tag = "R3" Then 'Detailed Debtor History
            'Setup journal criteria
            jour = ""
            If lstJour.selCount > 0 Then
                If lstJour.Selected(0) = False Then
                    For i = 1 To lstJour.ListCount - 1
                        If lstJour.Selected(i) = True Then
                            If Len(jour) = 0 Then
                                jour = Left(lstJour.List(i), (InStr(lstJour.List(i), "-")) - 1)
                            Else
                                jour = jour & ", " & Left(lstJour.List(i), (InStr(lstJour.List(i), "-")) - 1)
                            End If
                        End If
                    Next i
                End If
            End If
            
            If chk1.Value = vbChecked Then
                stDate = ""
                endDate = Format(DTPick.Value, gDateFmt)
            Else
                stDate = Format(dtDbtDate(0).Value, gDateFmt)
                endDate = Format(dtDbtDate(1).Value, gDateFmt)
            End If
        ElseIf Me.Tag = "P" Then    'Open Payables
            stDate = "Date(" & Year(dtDbtDate(0).Value) & ", " & Month(dtDbtDate(0).Value) & ", " & day(dtDbtDate(0).Value) & ")"
            endDate = "Date(" & Year(DateAdd("d", 1, dtDbtDate(1).Value)) & ", " & Month(DateAdd("d", 1, dtDbtDate(1).Value)) & ", " & day(DateAdd("d", 1, dtDbtDate(1).Value)) & ")"
        
            'Setup journal criteria
            jour = ""
            If lstJour.selCount > 0 Then
                If lstJour.Selected(0) = False Then
                    For i = 1 To lstJour.ListCount - 1
                        If lstJour.Selected(i) = True Then
                            If Len(jour) = 0 Then
                                jour = "'" & Left(lstJour.List(i), (InStr(lstJour.List(i), "-")) - 1) & "'"
                            Else
                                jour = jour & ", '" & Left(lstJour.List(i), (InStr(lstJour.List(i), "-")) - 1) & "'"
                            End If
                        End If
                    Next i
                Else
                    For i = 1 To lstJour.ListCount - 1
                        If Len(jour) = 0 Then
                            jour = "'" & Left(lstJour.List(i), (InStr(lstJour.List(i), "-")) - 1) & "'"
                        Else
                            jour = jour & ", '" & Left(lstJour.List(i), (InStr(lstJour.List(i), "-")) - 1) & "'"
                        End If
                    Next i
                End If
            End If
        
        ElseIf Me.Tag = "P2" Or Me.Tag = "P3" Then    'Detailed/Summarised Supplier History
            stDate = Format(dtDbtDate(0).Value, gDateFmt)
            endDate = Format(DateAdd("d", 1, dtDbtDate(1).Value), gDateFmt)
        ElseIf Me.Tag = "DS" Then 'Debtors Statement
            'Setup journal criteria
            jour = ""
            If lstJour.selCount > 0 Then
                If lstJour.Selected(0) = False Then
                    For i = 1 To lstJour.ListCount - 1
                        If lstJour.Selected(i) = True Then
                            If Len(jour) = 0 Then
                                jour = Left(lstJour.List(i), (InStr(lstJour.List(i), "-")) - 1)
                            Else
                                jour = jour & ", " & Left(lstJour.List(i), (InStr(lstJour.List(i), "-")) - 1)
                            End If
                        End If
                    Next i
                Else
                    For i = 1 To lstJour.ListCount - 1
                        If Len(jour) = 0 Then
                            jour = Left(lstJour.List(i), (InStr(lstJour.List(i), "-")) - 1)
                        Else
                            jour = jour & ", " & Left(lstJour.List(i), (InStr(lstJour.List(i), "-")) - 1)
                        End If
                    Next i
                End If
            End If
        Else
            'Setup journal criteria
            jour = ""
            If lstJour.selCount > 0 Then
                If lstJour.Selected(0) = False Then
                    For i = 1 To lstJour.ListCount - 1
                        If lstJour.Selected(i) = True Then
                            If Len(jour) = 0 Then
                                jour = "'" & Left(lstJour.List(i), (InStr(lstJour.List(i), "-")) - 1) & "'"
                            Else
                                jour = jour & ", '" & Left(lstJour.List(i), (InStr(lstJour.List(i), "-")) - 1) & "'"
                            End If
                        End If
                    Next i
                Else
                    For i = 1 To lstJour.ListCount - 1
                        If Len(jour) = 0 Then
                            jour = "'" & Left(lstJour.List(i), (InStr(lstJour.List(i), "-")) - 1) & "'"
                        Else
                            jour = jour & ", '" & Left(lstJour.List(i), (InStr(lstJour.List(i), "-")) - 1) & "'"
                        End If
                    Next i
                End If
            End If
            
            stDate = "Date(" & Year(DateAdd("d", 1, DTPick.Value)) & ", " & Month(DateAdd("d", 1, DTPick.Value)) & ", " & day(DateAdd("d", 1, DTPick.Value)) & ")"
        End If
        
        'Setup Customer criteria
        cust_parameter = ""
        For i = 0 To lstCust.ListCount - 1
            If i = 0 Then
                txtCust$ = lstCust.ItemData(i)
                cust_parameter = cust_parameter & lstCust.List(i) & "/"
            Else
                txtCust$ = txtCust$ & ", " & lstCust.ItemData(i)
                cust_parameter = cust_parameter & lstCust.List(i) & "/"
            End If
        Next i
        
        'Setup Supplier criteria
        supp_parameter = ""
        For i = 0 To lstSupp.ListCount - 1
            If i = 0 Then
                txtSupp$ = lstSupp.ItemData(i)
                supp_parameter = supp_parameter & lstSupp.List(i) & "/"
            Else
                txtSupp$ = txtSupp$ & ", " & lstSupp.ItemData(i)
                supp_parameter = supp_parameter & lstSupp.List(i) & "/"
            End If
        Next i
        
        Select Case Me.Tag
        Case "R"    'Open Receivables
        
            If chk.Value = vbChecked Then
                frmTxt$ = "{transaction_file.company_code} = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND {transaction_file.transaction_date} < " & stDate
                
                If Trim(jour) <> "" Then
                    frmTxt$ = frmTxt$ & " AND {transaction_file.journal_code} IN [" & Trim(jour) & "] "
                End If
                
                If cmbJType <> vALL And cmbJType.ListIndex > -1 Then
                    frmTxt$ = frmTxt$ & " AND {transaction_file.journal_type} = '" & Left(cmbJType.Text, (InStr(cmbJType.Text, "-")) - 1) & "' "
                End If
                    
                If lstCust.ListCount > 0 Then
                    frmTxt$ = frmTxt$ & " AND {transaction_file.customer} in [" & txtCust$ & "]"
                End If
                frmTxt$ = frmTxt$ & " AND {journal.type} = ""R"""
                
                rptTitle = "Open Receivables Detailed Report"
                rptName = gRPTDIR & "open_item_det.rpt"
            
                ReDim subfrmTxt(1)
                subfrmTxt(1) = "paid_off-{transaction_file.transaction_date} < " & stDate
                
            Else
                frmTxt$ = "{open_item_view1.company_code} = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND {open_item_view1.transaction_date} < " & stDate
                
                If Trim(jour) <> "" Then
                    frmTxt$ = frmTxt$ & " AND {open_item_view1.journal_code} IN [" & Trim(jour) & "] "
                End If
                
                If cmbJType <> vALL And cmbJType.ListIndex > -1 Then
                    frmTxt$ = frmTxt$ & " AND {open_item_view1.journal_type} = '" & Left(cmbJType.Text, (InStr(cmbJType.Text, "-")) - 1) & "' "
                End If
                    
                'Accounting Mod #3
                If lstCust.ListCount > 0 Then
                    frmTxt$ = frmTxt$ & " AND {open_item_view1.customer} in [" & txtCust$ & "]"
                End If
                frmTxt$ = frmTxt$ & " AND {journal.type} = ""R"""
                
                rptTitle = "Open Receivables Report"
                rptName = gRPTDIR & "open_item_receivables.rpt"
            
                ReDim subfrmTxt(0)

            End If
            ReDim param(5)
            param(1) = Trim(jour)
            param(2) = Trim(cmbJType.Text)
            param(3) = cust_parameter
            If optBal(0).Value = True Then
                param(4) = "1"
            Else
                param(4) = "0"
            End If
            param(5) = CStr(Format(DTPick.Value, gDateFmt))
            ReDim sort(0)
            frmGrpTxt = ""
            
        Case "R1"       'Aged Receivables
            frmTxt$ = "{open_item_view1.company_code} = " & cmbComp.ItemData(cmbComp.ListIndex)
            
            If Trim(jour) <> "" Then
                frmTxt$ = frmTxt$ & " AND {open_item_view1.journal_code} IN [" & Trim(jour) & "] "
            End If
            
            If cmbJType <> vALL And cmbJType.ListIndex > -1 Then
                frmTxt$ = frmTxt$ & " AND {open_item_view1.journal_type} = '" & Left(cmbJType.Text, (InStr(cmbJType.Text, "-")) - 1) & "' "
            End If
                
            If lstCust.ListCount > 0 Then
                frmTxt$ = frmTxt$ & " AND {open_item_view1.customer} in [" & txtCust$ & "]"
            End If
            If lstSupp.ListCount > 0 Then
                frmTxt$ = frmTxt$ & " AND {open_item_view1.supplier} in [" & txtSupp$ & "]"
            End If
        
            frmTxt$ = frmTxt$ & " AND {journal.type} = ""R"" "
            frmTxt$ = frmTxt$ & " AND {open_item_view1.transaction_date} < " & stDate
            rptTitle = "Aged Receivables Report"
            rptName = gRPTDIR & "aged.rpt"
            ReDim param(5)
            param(1) = CStr(Year(DTPick.Value) & ", " & Month(DTPick.Value) & ", " & day(DTPick.Value))
            param(2) = cust_parameter
            param(3) = Trim(jour)
            param(4) = Trim(cmbJType.Text)
            param(5) = CStr(chk.Value)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
        
        Case "R2"   'Open Item Reservation Statement
            frmTxt$ = "{open_item_view.company_code} = " & cmbComp.ItemData(cmbComp.ListIndex)
    
            If Trim(jour) <> "" Then
                frmTxt$ = frmTxt$ & " AND {open_item_view.journal_code} IN [" & Trim(jour) & "] "
            End If
            
            If cmbJType <> vALL And cmbJType.ListIndex > -1 Then
                frmTxt$ = frmTxt$ & " AND {open_item_view.journal_type} = '" & Left(cmbJType.Text, (InStr(cmbJType.Text, "-")) - 1) & "' "
            End If
                
            'Accounting Mod #3
            If lstCust.ListCount > 0 Then
                frmTxt$ = frmTxt$ & " AND {open_item_view.customer} in [" & txtCust$ & "]"
            End If
            If lstSupp.ListCount > 0 Then
                frmTxt$ = frmTxt$ & " AND {open_item_view.supplier} in [" & txtSupp$ & "]"
            End If

            frmTxt$ = frmTxt$ & " AND {open_item_view.type} = ""R""  "
            frmTxt$ = frmTxt$ & " AND {transaction_detail.leg_number} > 0"
            rptTitle = "Open Item Reservation Statement"
            rptName = gRPTDIR & "open_item_res.rpt"
            ReDim param(4)
            param(1) = CStr(Format(DTPick.Value, gDateFmt))
            param(2) = Trim(jour)
            param(3) = Trim(cmbJType.Text)
            param(4) = cust_parameter
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
        
        Case "R3"       'Detailed Debtors History
            If lstCust.ListCount <= 0 Then
                If MsgBox("Warning : This may take several minutes to run. Do you wish to continue?", vbYesNo, GetAppTitle) = vbNo Then
                    Exit Sub
                End If
            End If
                        
            If stDate = "" Then
                rptTitle = "Detailed Debtors History As Of " & endDate
            Else
                rptTitle = "Detailed Debtors History Between " & stDate & " And " & endDate
            End If
            rptName = gRPTDIR & "det_debtor_history.rpt"
            ReDim param(5)
            param(1) = CStr(cmbComp.ItemData(cmbComp.ListIndex))
            param(2) = CStr(jour)
            param(3) = CStr(txtCust$)
            param(4) = CStr(stDate)
            param(5) = CStr(endDate)
            
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
            
        Case "P"        'Open Payables
            frmTxt$ = "{transaction_file.company_code} = " & cmbComp.ItemData(cmbComp.ListIndex)
        
            'Ignore the first selection of [All]
            If cmbCur.ListIndex > 0 Then
                frmTxt$ = frmTxt$ & " AND {transaction_file.currency_code} = '" & Trim(Left(cmbCur.Text, (InStr(cmbCur.Text, "-")) - 1)) & "'"
            End If
            
            If Trim(jour) <> "" Then
                frmTxt$ = frmTxt$ & " AND {transaction_file.journal_code} IN [" & Trim(jour) & "] "
            End If

            If cmbJType <> vALL And cmbJType.ListIndex > -1 Then
                frmTxt$ = frmTxt$ & " AND {transaction_file.journal_type} = '" & Left(cmbJType.Text, (InStr(cmbJType.Text, "-")) - 1) & "' "
            End If
                
            If lstCust.ListCount > 0 Then
                frmTxt$ = frmTxt$ & " AND {transaction_file.customer} in [" & txtCust$ & "]"
            End If
            If lstSupp.ListCount > 0 Then
                frmTxt$ = frmTxt$ & " AND {transaction_file.supplier} in [" & txtSupp$ & "]"
            End If
            frmTxt$ = frmTxt$ & " AND {journal.type} = ""P"" "
            frmTxt$ = frmTxt$ & " AND {transaction_file.transaction_date} >= " & stDate
            frmTxt$ = frmTxt$ & " AND {transaction_file.transaction_date} < " & endDate
            
            If chk.Value = vbChecked Then
                rptTitle = "Open Payables Detailed Report"
                rptName = gRPTDIR & "open_item_det.rpt"
            Else
                rptTitle = "Open Payables Report"
                rptName = gRPTDIR & "open_itemPay.rpt"
            End If
            ReDim param(4)
            param(1) = CStr(Format(DTPick.Value, gDateFmt))
            param(2) = Trim(jour)
            param(3) = Trim(cmbJType.Text)
            param(4) = cust_parameter
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
            
        Case "P1"   'Aged payables
            frmTxt$ = "{open_item_view1.company_code} = " & cmbComp.ItemData(cmbComp.ListIndex)
            
            If Trim(jour) <> "" Then
                frmTxt$ = frmTxt$ & " AND {open_item_view1.journal_code} IN [" & Trim(jour) & "] "
            End If
            
            If cmbJType <> vALL And cmbJType.ListIndex > -1 Then
                frmTxt$ = frmTxt$ & " AND {open_item_view1.journal_type} = '" & Left(cmbJType.Text, (InStr(cmbJType.Text, "-")) - 1) & "' "
            End If
                
            'Accounting Mod #3
            If lstCust.ListCount > 0 Then
                frmTxt$ = frmTxt$ & " AND {open_item_view1.customer} in [" & txtCust$ & "]"
            End If
            If lstSupp.ListCount > 0 Then
                frmTxt$ = frmTxt$ & " AND {open_item_view1.supplier} in [" & txtSupp$ & "]"
            End If

            frmTxt$ = frmTxt$ & " AND {journal.type} = ""P"""
            'frmTxt$ = frmTxt$ & " AND {open_item_view.paid_date} > " & stDate
            rptTitle = "Aged Payables Report"
            rptName = gRPTDIR & "aged.rpt"
            ReDim param(5)
            param(1) = CStr(Year(DTPick.Value) & ", " & Month(DTPick.Value) & ", " & day(DTPick.Value))
            param(2) = cust_parameter
            param(3) = Trim(jour)
            param(4) = Trim(cmbJType.Text)
            param(5) = CStr(chk.Value)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""

        Case "P2", "P3"   'Detailed Supplier History
            If lstSupp.ListCount <= 0 Then
                If MsgBox("Warning : This may take several minutes to run. Do you wish to continue?", vbYesNo, GetAppTitle) = vbNo Then
                    Exit Sub
                End If
            End If
            
            If Me.Tag = "P2" Then
                rptTitle = "Detailed Supplier History"
                rptName = gRPTDIR & "det_supplier_history.rpt"
            Else
                rptTitle = "Summarised Supplier History"
                rptName = gRPTDIR & "supplier_history_summary.rpt"
            End If
            
            ReDim param(4)
            param(1) = CStr(cmbComp.ItemData(cmbComp.ListIndex))
            param(2) = CStr(txtSupp$)
            param(3) = CStr(stDate)
            param(4) = CStr(endDate)
            
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""

        Case "DS"       'Debtors Statement
                    
            If optStatementType(0).Value = True Then
                rptTitle = "Debtors Statement"
                rptName = gRPTDIR & "debtors_statement.rpt"
            Else
                rptTitle = "Bill To Debtors Statement"
                rptName = gRPTDIR & "debtors_statement_thirdparty.rpt"
            End If
            
            ReDim param(8)
            param(1) = gOffID
            param(2) = gDeptID
            param(3) = cmbComp.ItemData(cmbComp.ListIndex)
            param(4) = Trim(jour)
            If cmbJType <> vALL And cmbJType.ListIndex > -1 Then
                param(5) = Left(cmbJType.Text, (InStr(cmbJType.Text, "-")) - 1)
            Else
                param(5) = ""
            End If
            'If cmbJType <> vALL And cmbJType.ListIndex > -1 Then
                param(6) = cmbCustMarket.ItemData(cmbCustMarket.ListIndex)
            'Else
            '    param(6) = 0
            'End If
            param(7) = txtCust$
            If optStatementType(0).Value = True Then
                param(8) = 0
            Else
                param(8) = 1
            End If
            
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
        
        End Select
         
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
        Exit Sub
    Case 1:   'close
        Unload Me
        Exit Sub
    End Select
    
End Sub

Private Sub Form_Activate()

    cmbComp_Click
    
End Sub

Private Sub Form_Load()
Dim i As Integer
Dim txtSQL$

    Loading = True
    
    'load user list
    txtSQL$ = "SELECT company_code, company_name FROM company ORDER by company_code"
    Call LoadBox(cmbComp, txtSQL, 0)
    If Val(gCoID) > 0 Then
        Call ChooseItem(cmbComp, CInt(gCoID))
    End If
    
    'load customer markets - only used for Debtors_Statement reports
    txtSQL$ = "SELECT id, description FROM lookup where type = 'CUSTOMER MARKET' AND id > 0 ORDER BY description"
    Call LoadBox_wText(cmbCustMarket, txtSQL, 0, vALL)
    
    'Load Currency combo box
    txtSQL$ = "SELECT DISTINCT 0, currency_code + ' - ' + description FROM curr ORDER by currency_code + ' - ' + description"
    Call LoadBox_wText(cmbCur, txtSQL, 0, vALL)
    Call ChooseText_wDash(cmbCur, gCurr)
    
    DTPick.Value = Now
    dtDbtDate(0).Value = Now
    dtDbtDate(1).Value = Now
    Loading = False
    
    Call InitForm(Me)
    
End Sub
