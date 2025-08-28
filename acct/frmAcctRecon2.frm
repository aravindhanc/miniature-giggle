VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAcctRecon2 
   Caption         =   "Bank Account Reconciliation"
   ClientHeight    =   6465
   ClientLeft      =   3135
   ClientTop       =   1095
   ClientWidth     =   6015
   LinkTopic       =   "Form1"
   ScaleHeight     =   6465
   ScaleWidth      =   6015
   Begin VB.ListBox lstCurrency 
      Height          =   1185
      Left            =   1440
      Style           =   1  'Checkbox
      TabIndex        =   2
      Top             =   2280
      Width           =   4335
   End
   Begin VB.ListBox lstOffice 
      Height          =   960
      Left            =   1440
      Style           =   1  'Checkbox
      TabIndex        =   0
      Top             =   120
      Width           =   4335
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "&Run Report"
      Height          =   375
      Index           =   0
      Left            =   840
      TabIndex        =   9
      Top             =   5880
      Width           =   1215
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "&Close"
      Height          =   375
      Index           =   1
      Left            =   3720
      TabIndex        =   10
      Top             =   5880
      Width           =   1215
   End
   Begin VB.CheckBox chk 
      Caption         =   "Include Detail"
      Height          =   375
      Left            =   4440
      TabIndex        =   8
      Top             =   5400
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.Frame Fra 
      Caption         =   "Customers"
      Height          =   1215
      Index           =   0
      Left            =   240
      TabIndex        =   11
      Top             =   3720
      Width           =   5535
      Begin VB.CommandButton btnopt 
         Caption         =   "Re&move"
         Height          =   255
         Index           =   1
         Left            =   4320
         TabIndex        =   5
         Top             =   720
         Width           =   975
      End
      Begin VB.CommandButton btnopt 
         Caption         =   "&Add"
         Height          =   255
         Index           =   0
         Left            =   4320
         TabIndex        =   4
         Top             =   360
         Width           =   975
      End
      Begin VB.ListBox lstCust 
         Height          =   840
         Left            =   120
         TabIndex        =   3
         Top             =   240
         Width           =   4095
      End
   End
   Begin VB.ListBox lstJour 
      Height          =   960
      Left            =   1440
      Style           =   1  'Checkbox
      TabIndex        =   1
      Top             =   1200
      Width           =   4335
   End
   Begin MSComCtl2.DTPicker dtPick 
      Height          =   300
      Index           =   0
      Left            =   1440
      TabIndex        =   6
      Top             =   5040
      Width           =   1395
      _ExtentX        =   2461
      _ExtentY        =   529
      _Version        =   393216
      Format          =   65929217
      CurrentDate     =   36804
   End
   Begin MSComCtl2.DTPicker dtPick 
      Height          =   300
      Index           =   1
      Left            =   4440
      TabIndex        =   7
      Top             =   5040
      Width           =   1395
      _ExtentX        =   2461
      _ExtentY        =   529
      _Version        =   393216
      Format          =   65929217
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
      Index           =   2
      Left            =   4080
      TabIndex        =   16
      Top             =   5040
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
      Left            =   840
      TabIndex        =   15
      Top             =   5070
      Width           =   495
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Booking Office:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   14
      Top             =   120
      Width           =   1215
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
      TabIndex        =   13
      Top             =   1200
      Width           =   735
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
      TabIndex        =   12
      Top             =   2280
      Width           =   855
   End
End
Attribute VB_Name = "frmAcctRecon2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Loading As Boolean
Dim txtSQL As String


Private Sub btnopt_Click(Index As Integer)
Dim txtSQL$
Dim searchStr$

    Select Case Index
    Case 0:     'Add customer report item
        
        LoadVBForm frmFindRef
        gCHANGE = False
        frmFindRef.optRef(0).Value = True
        frmFindRef.optRef(1).enabled = False
        frmFindRef.Show vbModal
        If gCHANGE = True Then
            ''lstCust.AddItem frmFindRef.grdList.TextMatrix(frmFindRef.grdList.Row, 2)
            lstCust.AddItem Trim$(frmFindRef.txtItem(0).Text)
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
    End Select

End Sub

Private Sub cmdMain_Click(Index As Integer)
Dim i As Integer
Dim cust_parameter As String
Dim txtCust$
Dim stDate As String
Dim endDate As String
Dim frmTxt$
Dim frmGrpTxt$
Dim sort() As String
Dim param() As String
Dim subfrmTxt() As String
Dim rptTitle As String
Dim rptName As String
Dim offices$
Dim journals$
Dim currencies As String
    
    If Index = 0 Then
        
        If lstOffice.ListCount > 0 Then
            If lstOffice.selCount <= 0 Then
                Call MsgBox("Select an office(s).", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        End If
        
        If lstJour.ListCount > 0 Then
            If lstJour.selCount <= 0 Then
                Call MsgBox("Select a Journal(s).", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        End If
    
        If lstCurrency.ListCount > 0 Then
            If lstCurrency.selCount <= 0 Then
                Call MsgBox("Select a Currency(s).", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        End If
    
        'Validate date ranges
        If CDate(dtPick(0).Value) > CDate(dtPick(1).Value) Then
            MsgBox "Please check the dates", vbOKOnly, GetAppTitle
            Exit Sub
        End If
    
        frmTxt$ = "{transaction_detail_view.company_code} = " & gCoID
        stDate = "Date(" & Year(dtPick(0).Value) & ", " & Month(dtPick(0).Value) & ", " & day(dtPick(0).Value) & ")"
        endDate = "Date(" & Year(dtPick(1).Value) & ", " & Month(dtPick(1).Value) & ", " & day(dtPick(1).Value) & ")"
        frmTxt$ = frmTxt$ & " AND {transaction_detail_view.transaction_date} IN " & stDate & " TO " & endDate
        
        'Determine office selection criteria
        offices = ""
        If lstOffice.Selected(0) = True Then  'All offices are selected
            For i = 1 To lstOffice.ListCount - 1
                If i = 1 Then
                    offices = lstOffice.ItemData(i)
                Else
                    offices = offices & ", " & lstOffice.ItemData(i)
                End If
            Next i
        Else    'only include selected offices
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
            
        If Trim$(offices) <> "" Then
            frmTxt$ = frmTxt$ & " AND {users.office_id} IN [" & offices & "]"
        End If
        
        'Determine journal selection criteria
        journals = ""
        If lstJour.Selected(0) = True Then  'All journals are selected
            For i = 1 To lstJour.ListCount - 1
                If i = 1 Then
                    journals = "'" & Trim$(Left$(lstJour.List(i), InStr(lstJour.List(i), "-") - 1)) & "'"
                Else
                    journals = journals & ", '" & Trim$(Left$(lstJour.List(i), InStr(lstJour.List(i), "-") - 1)) & "'"
                End If
            Next i
        Else    'only include selected journals
            For i = 1 To lstJour.ListCount - 1
                If lstJour.Selected(i) = True Then
                    If Len(journals) = 0 Then
                        journals = "'" & Trim$(Left$(lstJour.List(i), InStr(lstJour.List(i), "-") - 1)) & "'"
                    Else
                        journals = journals & ", '" & Trim$(Left$(lstJour.List(i), InStr(lstJour.List(i), "-") - 1)) & "'"
                    End If
                End If
            Next i
        End If
        
        If Trim$(journals) <> "" Then
            frmTxt$ = frmTxt$ & " AND {transaction_detail_view.journal_code} IN [" & journals & "]"
        End If

        'Determine currency selection criteria
        currencies = ""
        If lstCurrency.Selected(0) = True Then  'All currencies are selected
            For i = 1 To lstCurrency.ListCount - 1
                If i = 1 Then
                    currencies = "'" & Trim$(Left$(lstCurrency.List(i), InStr(lstCurrency.List(i), "-") - 1)) & "'"
                Else
                    currencies = currencies & ", '" & Trim$(Left$(lstCurrency.List(i), InStr(lstCurrency.List(i), "-") - 1)) & "'"
                End If
            Next i
        Else    'only include selected currencies
            For i = 1 To lstCurrency.ListCount - 1
                If lstCurrency.Selected(i) = True Then
                    If Len(currencies) = 0 Then
                        currencies = "'" & Trim$(Left$(lstCurrency.List(i), InStr(lstCurrency.List(i), "-") - 1)) & "'"
                    Else
                        currencies = currencies & ", '" & Trim$(Left$(lstCurrency.List(i), InStr(lstCurrency.List(i), "-") - 1)) & "'"
                    End If
                End If
            Next i
        End If
        
        If Trim$(currencies) <> "" Then
            frmTxt$ = frmTxt$ & " AND {transaction_detail_view.currency_code} IN [" & currencies & "]"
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
        
        If lstCust.ListCount > 0 Then
            frmTxt$ = frmTxt$ & " AND {transaction_detail_view.customer_id} in [" & txtCust$ & "]"
        End If
        
        'Include search criteria - creation date of transactions
        If Chk.Value = 1 Then
        End If

        'Set Parameter List
        ReDim param(6)
        If lstOffice.Selected(0) = True Then
            param(1) = vALL
        Else
            param(1) = ""
            For i = 1 To lstOffice.ListCount - 1
                If lstOffice.Selected(i) = True Then
                    If Len(param(1)) = 0 Then
                        param(1) = Trim$(lstOffice.List(i))
                    Else
                        param(1) = param(1) & ", " & Trim$(lstOffice.List(i))
                    End If
                End If
            Next i
        End If
        If lstJour.Selected(0) = True Then
            param(2) = vALL
        Else
            param(2) = ""
            For i = 1 To lstJour.ListCount - 1
                If lstJour.Selected(i) = True Then
                    If Len(param(2)) = 0 Then
                        param(2) = Trim$(lstJour.List(i))
                    Else
                        param(2) = param(2) & ", " & Trim$(lstJour.List(i))
                    End If
                End If
            Next i
        End If
        If lstCurrency.Selected(0) = True Then
            param(3) = vALL
        Else
            param(3) = ""
            For i = 1 To lstCurrency.ListCount - 1
                If lstCurrency.Selected(i) = True Then
                    If Len(param(3)) = 0 Then
                        param(3) = Trim$(lstCurrency.List(i))
                    Else
                        param(3) = param(3) & ", " & Trim$(lstCurrency.List(i))
                    End If
                End If
            Next i
        End If
        param(4) = Trim$(cust_parameter)
        param(5) = Trim$(Format(dtPick(0).Value, gDateFmt))
        param(6) = Trim$(Format(dtPick(1).Value, gDateFmt))
'        If chk.Value = 1 Then
'            param(3) = Trim$(Format(dtPick(0).Value, gDateFmt))
'            param(4) = Trim$(Format(dtPick(1).Value, gDateFmt))
'        Else
'            param(3) = ""
'            param(4) = ""
'        End If
        ReDim sort(0)
        ReDim subfrmTxt(0)
        frmGrpTxt = ""
        rptTitle = "Bank Reconciliation"
        rptName = gRPTDIR & "bankRec2.rpt"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    Else
        Unload Me
    End If
End Sub

Private Sub Form_Load()
    Loading = True
    
    txtSQL$ = "SELECT office_id, office_name FROM office WHERE office.company_code = " & gCoID & " ORDER BY office_name"
    txtSQL$ = txtSQL$ & "; SELECT 0, journal_code + '-' + description FROM journal WHERE company_code = " & gCoID & " AND type = 'R' ORDER BY journal_code"
    txtSQL$ = txtSQL$ & "; SELECT DISTINCT 0, currency_code + ' - ' + description FROM curr WHERE currency_type = 2 AND base_currency = '" & gCurr & "' ORDER by currency_code + ' - ' + description"

    'Load Office combo box
    Call LoadBox_wText(lstOffice, txtSQL$, 0, vALL)
    lstOffice.Selected(0) = True
    
    'Load Journal combo box
    Call LoadBox_wText2(lstJour, RECSET(4).NextRecordset, 0, vALL)
    lstJour.Selected(0) = True
    
    'Load Journal combo box
    Call LoadBox_wText2(lstCurrency, RECSET(4).NextRecordset, 0, vALL)
    lstCurrency.Selected(0) = True

    lstCust.clear
    dtPick(0).Format = dtpCustom
    dtPick(0).CustomFormat = gDateFmt
    dtPick(0).Value = Format(Now, gDateFmt)
    dtPick(1).Format = dtpCustom
    dtPick(1).CustomFormat = gDateFmt
    dtPick(1).Value = Now

    Loading = False
End Sub

Private Sub lstCurrency_Click()
Dim i As Integer
    
    'Select/Deselect appropriate currencies within the list
    If lstCurrency.ListIndex = 0 Then
        For i = 1 To lstCurrency.ListCount - 1
            lstCurrency.Selected(i) = False
        Next i
    Else
        lstCurrency.Selected(0) = False
    End If

End Sub

Private Sub lstJour_Click()
Dim i As Integer
    
    'Select/Deselect appropriate journals within the list
    If lstJour.ListIndex = 0 Then
        For i = 1 To lstJour.ListCount - 1
            lstJour.Selected(i) = False
        Next i
    Else
        lstJour.Selected(0) = False
    End If
End Sub

Private Sub lstOffice_Click()
Dim i As Integer
    
    'Select/Deselect appropriate offices within the list
    If lstOffice.ListIndex = 0 Then
        For i = 1 To lstOffice.ListCount - 1
            lstOffice.Selected(i) = False
        Next i
    Else
        lstOffice.Selected(0) = False
    End If
End Sub
