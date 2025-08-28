VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmEstCostsRpt 
   Caption         =   "Estimated Contract Costs Report"
   ClientHeight    =   6720
   ClientLeft      =   1020
   ClientTop       =   585
   ClientWidth     =   9210
   LinkTopic       =   "Form1"
   ScaleHeight     =   6720
   ScaleWidth      =   9210
   Begin VB.PictureBox pBox1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   495
      Left            =   0
      ScaleHeight     =   495
      ScaleWidth      =   9210
      TabIndex        =   6
      Top             =   6225
      Width           =   9210
      Begin VB.CommandButton cmdBack 
         Caption         =   "<<Back"
         Height          =   315
         Left            =   360
         TabIndex        =   10
         Top             =   50
         Width           =   1215
      End
      Begin VB.CommandButton cmdNext 
         Caption         =   "Next>>"
         Height          =   315
         Left            =   2280
         TabIndex        =   9
         Top             =   50
         Width           =   1215
      End
      Begin VB.CommandButton cmdClose 
         Caption         =   "&Close"
         Height          =   315
         Left            =   6480
         TabIndex        =   8
         Top             =   50
         Width           =   1215
      End
      Begin VB.CommandButton cmdRpt 
         Caption         =   "&Report"
         Height          =   315
         Left            =   4440
         TabIndex        =   7
         Top             =   50
         Width           =   1215
      End
   End
   Begin VB.Frame frame 
      Caption         =   "Selection Criteria 1 :"
      Height          =   6000
      Index           =   1
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   8000
      Begin VB.ListBox lstCountries 
         Height          =   2085
         Left            =   4200
         Style           =   1  'Checkbox
         TabIndex        =   15
         Top             =   600
         Width           =   3135
      End
      Begin VB.ListBox lstCurrencies 
         Height          =   1860
         Left            =   4200
         Style           =   1  'Checkbox
         TabIndex        =   14
         Top             =   3360
         Width           =   3135
      End
      Begin VB.ListBox lstStatus 
         Height          =   1860
         Left            =   360
         Style           =   1  'Checkbox
         TabIndex        =   13
         Top             =   3360
         Width           =   3135
      End
      Begin VB.ListBox lstContTypes 
         Height          =   2085
         Left            =   360
         Style           =   1  'Checkbox
         TabIndex        =   12
         Top             =   600
         Width           =   3135
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   315
         Index           =   0
         Left            =   1680
         TabIndex        =   1
         Top             =   5520
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   56492035
         CurrentDate     =   36942
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   315
         Index           =   1
         Left            =   4680
         TabIndex        =   2
         Top             =   5520
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   56492035
         CurrentDate     =   36942
      End
      Begin VB.Label Label4 
         Caption         =   "Cost Currencies :"
         Height          =   255
         Left            =   4200
         TabIndex        =   19
         Top             =   3120
         Width           =   1335
      End
      Begin VB.Label Label3 
         Caption         =   "Countries :"
         Height          =   255
         Left            =   4200
         TabIndex        =   18
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label Label2 
         Caption         =   "Status :"
         Height          =   255
         Left            =   360
         TabIndex        =   17
         Top             =   3120
         Width           =   855
      End
      Begin VB.Label Label1 
         Caption         =   "Contract Types :"
         Height          =   255
         Left            =   360
         TabIndex        =   16
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label lbl3 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Cost From Date :"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   5
         Left            =   360
         TabIndex        =   4
         Top             =   5550
         Width           =   1335
      End
      Begin VB.Label lbl3 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Cost To Date :"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   1
         Left            =   3480
         TabIndex        =   3
         Top             =   5550
         Width           =   1215
      End
   End
   Begin VB.Frame frame 
      Caption         =   "Selection Criteria 2 :"
      Height          =   6000
      Index           =   2
      Left            =   240
      TabIndex        =   5
      Top             =   120
      Width           =   8000
      Begin Odyssey.ctlGetOfficeDept ctlGetOfficeDept1 
         Height          =   2895
         Left            =   360
         TabIndex        =   11
         Top             =   600
         Width           =   7095
         _ExtentX        =   12515
         _ExtentY        =   5106
      End
   End
End
Attribute VB_Name = "frmEstCostsRpt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Boolean

Private Sub cmdClose_Click()
    Unload Me
End Sub
Private Sub cmdRpt_Click()

    Dim offices             As String
    Dim departments         As String
    Dim contractTypes       As String
    Dim currencies          As String
    Dim countries           As String
    Dim status              As String
    Dim costCurrency        As String
    Dim costFromdate        As String
    Dim costToDate          As String
    
    
    Dim frmTxt              As String
    Dim frmGrpTxt           As String
    Dim sort()              As String
    Dim param()             As String
    Dim subfrmTxt()         As String
    Dim rptTitle            As String
    Dim rptName             As String
    
    Dim i                   As Integer
    Dim mTxt                As String
    
    offices = Replace(Me.ctlGetOfficeDept1.GetSelectedOfficesKey, vbTab, ",")
    departments = Replace(Me.ctlGetOfficeDept1.GetSelectedDepartmentsKey, vbTab, ",")

    If Len(offices) < 1 Then
        mTxt = "office"
        GoTo CR_ERR
    End If
    If Len(departments) < 1 Then
        mTxt = "department"
        GoTo CR_ERR
    End If
    If lstCountries.selCount = 0 Then
        mTxt = "country"
        GoTo CR_ERR
    End If
    If lstContTypes.selCount = 0 Then
        mTxt = "contract type"
        GoTo CR_ERR
    End If
    If lstCurrencies.selCount = 0 Then
        mTxt = "currency"
        GoTo CR_ERR
    End If
    If lstStatus.selCount = 0 Then
        mTxt = "status"
        GoTo CR_ERR
    End If
    If DTPick(0).Value > DTPick(1).Value Then
        MsgBox "Date criteria is invalid.", vbExclamation, GetAppTitle
        GoTo CR_END
    End If
            
    contractTypes = ""
    If lstContTypes.Selected(0) = False Then  'All contract types are selected
        For i = 1 To lstContTypes.ListCount - 1
            If lstContTypes.Selected(i) = True Then
                If Len(contractTypes) = 0 Then
                    contractTypes = lstContTypes.ItemData(i)
                Else
                    contractTypes = contractTypes & ", " & lstContTypes.ItemData(i)
                End If
            End If
        Next i
    End If
            
    costCurrency = ""
    If lstCurrencies.Selected(0) = False Then  'All currencies are selected
        For i = 1 To lstCurrencies.ListCount - 1
            If lstCurrencies.Selected(i) = True Then
                If Len(costCurrency) = 0 Then
                    costCurrency = "'" & Trim(Left(lstCurrencies.List(i), InStr(lstCurrencies.List(i), "-") - 1)) & "'"
                Else
                    costCurrency = costCurrency & ", '" & Trim(Left(lstCurrencies.List(i), InStr(lstCurrencies.List(i), "-") - 1)) & "'"
                End If
            End If
        Next i
    End If
    status = ""
    If lstStatus.Selected(0) = False Then  'All status are selected
        For i = 1 To lstStatus.ListCount - 1
            If lstStatus.Selected(i) = True Then
                If Len(status) = 0 Then
                    status = "'" & mId(lstStatus.List(i), InStr(lstStatus.List(i), "(") + 1, 1) & "'"
                Else
                    status = status & ", '" & mId(lstStatus.List(i), InStr(lstStatus.List(i), "(") + 1, 1) & "'"
                End If
            End If
        Next i
    End If
                
    countries = ""
    If lstCountries.Selected(0) = False Then  'All countries are selected
        For i = 1 To lstCountries.ListCount - 1
            If lstCountries.Selected(i) = True Then
                If Len(countries) = 0 Then
                    countries = lstCountries.ItemData(i)
                Else
                    countries = countries & ", " & lstCountries.ItemData(i)
                End If
            End If
        Next i
    End If
                
    costFromdate = ""
    costToDate = ""
    costFromdate = "Date(" & Year(DTPick(0).Value) & ", " & Month(DTPick(0).Value) & ", " & day(DTPick(0).Value) & ")"
    costToDate = "Date(" & Year(DTPick(1).Value + 1) & ", " & Month(DTPick(1).Value + 1) & ", " & day(DTPick(1).Value + 1) & ")"
    
    frmTxt = frmTxt & "(({contract_detail.start_date} in " & costFromdate & " to " & costToDate & ") or ({contract_detail.end_date} in " & costFromdate & " to " & costToDate & ") or (" & costFromdate & " in {contract_detail.start_date} to {contract_detail.end_date}) or (" & costToDate & " in {contract_detail.start_date} to {contract_detail.end_date}))"
    If contractTypes <> "" Then
        frmTxt = frmTxt & " AND {contract.supplier_code} IN [" & contractTypes & "]"
    End If
    If costCurrency <> "" Then
        frmTxt = frmTxt & " AND {contract.currency_code} IN [" & costCurrency & "]"
    End If
    If status <> "" Then
        frmTxt = frmTxt & " AND {contract.status1} IN [" & status & "]"
    End If
    If offices <> "" Then
        frmTxt = frmTxt & " AND {contract.office_id} IN [" & offices & "]"
    End If
    If departments <> "" Then
        frmTxt = frmTxt & " AND {contract.department_id} IN [" & departments & "]"
    End If
    If countries <> "" Then
        frmTxt = frmTxt & " AND {contract.country_id} IN [" & countries & "]"
    End If

    ReDim sort(0)
    ReDim subfrmTxt(0)
    frmGrpTxt = ""
    
    rptTitle = "Contracts with Estimated Costs"
    rptName = gRPTDIR & "contracts_estimated.rpt"
    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    
CR_END:
    Exit Sub
CR_ERR:
    MsgBox "Please select at least one " & mTxt & ".", vbInformation, GetAppTitle
    GoTo CR_END
End Sub
Private Sub cmdBack_Click()
    frame(1).Visible = True
    frame(2).Visible = False
    cmdBack.enabled = False
    cmdNext.enabled = True
    
End Sub
Private Sub cmdNext_Click()
    frame(1).Visible = False
    frame(2).Visible = True
    cmdBack.enabled = True
    cmdNext.enabled = False
End Sub
Private Sub Form_Load()

    Dim txtSQL  As String
    Dim X       As String
    Dim i       As Integer

    Loading = True
    
    X = gDB.ConnectionString

    Me.ctlGetOfficeDept1.ConnectionString = X
    
    For i = Me.frame.LBound To Me.frame.UBound
        frame(i).height = Me.height - (Me.pbox1.height + 450)
        frame(i).Left = 0
        frame(i).Top = 0
        frame(i).width = Me.width - 150
        frame(i).Visible = False
    Next i
    
    
    'Set date selection formats
    For i = 0 To 1
        DTPick(i).Format = dtpCustom
        DTPick(i).CustomFormat = gDateFmt
        DTPick(i).Value = Format(Now, gDateFmt)
    Next i
       
    txtSQL = "SELECT id, description FROM lookup WHERE type = 'CONTRACT TYPE' AND id NOT IN (0, 3, 6, 9, 11) ORDER BY description"
    txtSQL = txtSQL & "; SELECT DISTINCT 0, currency_code + ' - ' + description FROM curr WHERE currency_type = 2 AND base_currency = '" & gCurr & "' ORDER by currency_code + ' - ' + description"
    txtSQL = txtSQL & "; SELECT country_id, country_name FROM country ORDER by country_name"
    Call LoadBox_wText(lstContTypes, txtSQL, 0, vALL)
    Call LoadBox_wText2(lstCurrencies, RECSET(4).NextRecordset, 0, vALL)
    Call LoadBox_wText2(lstCountries, RECSET(4).NextRecordset, 0, vALL)
    lstContTypes.Selected(0) = True
    lstCurrencies.Selected(0) = True
    lstCountries.Selected(0) = True
    
    lstStatus.AddItem "All", 0
    lstStatus.AddItem "Loading(L)", 1             'L
    lstStatus.AddItem "Pending(P)", 2             'P
    lstStatus.AddItem "On Sale(S)", 3             'S
    lstStatus.AddItem "Internal Sale Only(I)", 4  'I
    lstStatus.AddItem "Closed(C)", 5              'C
    lstStatus.Selected(0) = True
    
    frame(1).Visible = True
    
    cmdBack.enabled = False
    
    Loading = False

End Sub

Private Sub lstContTypes_Click()
    Dim i As Integer
    If Loading Then Exit Sub
    If lstContTypes.ListIndex = 0 Then
        For i = 1 To lstContTypes.ListCount - 1
            lstContTypes.Selected(i) = False
        Next i
    Else
        lstContTypes.Selected(0) = False
    End If
End Sub

Private Sub lstCountries_Click()
    Dim i As Integer
    If Loading Then Exit Sub
    If lstCountries.ListIndex = 0 Then
        For i = 1 To lstCountries.ListCount - 1
            lstCountries.Selected(i) = False
        Next i
    Else
        lstCountries.Selected(0) = False
    End If
End Sub

Private Sub lstCurrencies_Click()
    Dim i As Integer
    If Loading Then Exit Sub
    If lstCurrencies.ListIndex = 0 Then
        For i = 1 To lstCurrencies.ListCount - 1
            lstCurrencies.Selected(i) = False
        Next i
    Else
        lstCurrencies.Selected(0) = False
    End If
End Sub
Private Sub lstStatus_Click()
    Dim i As Integer
    If Loading Then Exit Sub
    If lstStatus.ListIndex = 0 Then
        For i = 1 To lstStatus.ListCount - 1
            lstStatus.Selected(i) = False
        Next i
    Else
        lstStatus.Selected(0) = False
    End If
End Sub
