VERSION 5.00
Begin VB.Form frmStatementCust 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Customise Statement"
   ClientHeight    =   3300
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4905
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3300
   ScaleWidth      =   4905
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame frm 
      Height          =   2655
      Left            =   120
      TabIndex        =   0
      Top             =   480
      Width           =   4695
      Begin VB.CommandButton cmdPrint 
         Caption         =   "View &Statement"
         Height          =   375
         Index           =   0
         Left            =   3240
         TabIndex        =   12
         Top             =   1680
         Width           =   1335
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "&Cancel"
         Height          =   375
         Index           =   1
         Left            =   3240
         TabIndex        =   13
         Top             =   2160
         Width           =   1335
      End
      Begin VB.CheckBox Chk 
         Caption         =   "Current"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   2
         Top             =   480
         Value           =   1  'Checked
         Width           =   1815
      End
      Begin VB.CheckBox Chk 
         Caption         =   "Year To Date"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   3
         Top             =   840
         Width           =   1335
      End
      Begin VB.CheckBox Chk 
         Caption         =   "Last Year"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   4
         Top             =   1200
         Width           =   975
      End
      Begin VB.CheckBox Chk 
         Caption         =   "Last Year To Date"
         Height          =   255
         Index           =   3
         Left            =   240
         TabIndex        =   5
         Top             =   1560
         Width           =   1815
      End
      Begin VB.CheckBox Chk 
         Caption         =   "Budget"
         Height          =   255
         Index           =   4
         Left            =   240
         TabIndex        =   6
         Top             =   1920
         Width           =   855
      End
      Begin VB.CheckBox Chk 
         Caption         =   "Budget Year To  Date"
         Height          =   255
         Index           =   5
         Left            =   240
         TabIndex        =   7
         Top             =   2280
         Width           =   1935
      End
      Begin VB.ComboBox cmbYear 
         Height          =   315
         Index           =   0
         Left            =   3120
         Style           =   2  'Dropdown List
         TabIndex        =   9
         Top             =   720
         Width           =   1455
      End
      Begin VB.ComboBox cmbMonth 
         Height          =   315
         Index           =   0
         Left            =   3120
         Style           =   2  'Dropdown List
         TabIndex        =   11
         Top             =   1080
         Width           =   1455
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Fiscal &Year:"
         Height          =   255
         Index           =   0
         Left            =   2040
         TabIndex        =   8
         Top             =   720
         Width           =   975
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "&Month:"
         Height          =   255
         Index           =   1
         Left            =   2160
         TabIndex        =   10
         Top             =   1080
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "&Please select columns you want to see in the report:"
         ForeColor       =   &H00C00000&
         Height          =   255
         Index           =   3
         Left            =   240
         TabIndex        =   1
         Top             =   240
         Width           =   3855
      End
   End
   Begin VB.Label lblStat 
      ForeColor       =   &H00C00000&
      Height          =   255
      Left            =   1560
      TabIndex        =   15
      Top             =   120
      Width           =   3135
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Statement:"
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   14
      Top             =   120
      Width           =   1335
   End
End
Attribute VB_Name = "frmStatementCust"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdPrint_Click(Index As Integer)
Dim sYear As String, sLastYear As String
Dim mnth As Integer, newMonth As Integer, i As Integer
Dim frmTxt As String
Dim frmGrpTxt$
Dim sort() As String
Dim rptName As String
Dim rptTitle As String
Dim param() As String
Dim subfrmTxt() As String
Dim txtSQL$
    frmTxt = ""
    Select Case Index
    Case 0: 'create report
        mnth = cmbMonth(0).ItemData(cmbMonth(0).ListIndex) 'month selected in cbo
    
        txtSQL$ = "SELECT fiscal_mo_begin FROM balance WHERE company_code = " & Chk(0).Tag & ""
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            i = 0
             If RECSET(0)("fiscal_mo_begin") = 1 Then
                    If mnth >= RECSET(0)("fiscal_mo_begin") Then
                        i = mnth
                    Else
                        i = mnth + 13
                    End If
                    newMonth = i
                    If i > mnth Then
                        newMonth = i
                    End If

                    If mnth > 12 Then
                        newMonth = mnth - 12
                    End If
            Else
                If mnth = 12 Then
                    newMonth = 1
                ElseIf RECSET(0)("fiscal_mo_begin") - mnth = 1 Then
                    newMonth = 13
                Else
                    newMonth = mnth
                End If
    
            End If
        End If

        newMonth = newMonth + 1
    
        txtSQL$ = "UPDATE statement SET stmt_year= '" & Trim$(cmbYear(0).Text) & "', stmt_month=" & newMonth & " WHERE statement_id = " & Me.Tag
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            Exit Sub
        End If
    
        frmTxt$ = "{statement.statement_id} = " & Me.Tag & " "
       
        ReDim param(8)
        If Chk(0).Value = vbChecked Then
            param(1) = 0
        Else
            param(1) = 1
        End If
        
        If Chk(1).Value = vbChecked Then
            param(2) = 0
        Else
            param(2) = 1
        End If
        
        If Chk(2).Value = vbChecked Then
            param(3) = 0
        Else
            param(3) = 1
        End If
        
        If Chk(3).Value = vbChecked Then
            param(4) = 0
        Else
            param(4) = 1
        End If
            
        If Chk(4).Value = vbChecked Then
            param(5) = 0
        Else
             param(5) = 1
        End If
        
        If Chk(5).Value = vbChecked Then
            param(6) = 0
        Else
            param(6) = 1
        End If
        param(7) = Trim$(cmbMonth(0).Text)
        param(8) = Trim$(cmbYear(0).Text)
        ReDim sort(0)
        ReDim subfrmTxt(0)
        frmGrpTxt = ""
        rptTitle = lblStat.Caption
        rptName = gRPTDIR & "statement.rpt"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
         
    Case 1: 'casel
        Unload Me
    End Select
    
End Sub

Private Sub Form_Activate()
    Dim txtSQL$
    Dim i As Integer
    txtSQL$ = "SELECT DISTINCT 0, fiscal_year FROM balance "
    Call LoadBox(cmbYear(0), txtSQL, 0)
    
    Call ChooseText(cmbYear(0), Format(Year(Now)))
    
    cmbMonth(0).AddItem "January"
    cmbMonth(0).ItemData(cmbMonth(i).NewIndex) = 1
    cmbMonth(0).AddItem "February"
    cmbMonth(0).ItemData(cmbMonth(i).NewIndex) = 2
    cmbMonth(0).AddItem "March"
    cmbMonth(0).ItemData(cmbMonth(i).NewIndex) = 3
    cmbMonth(0).AddItem "April"
    cmbMonth(0).ItemData(cmbMonth(i).NewIndex) = 4
    cmbMonth(0).AddItem "May"
    cmbMonth(0).ItemData(cmbMonth(i).NewIndex) = 5
    cmbMonth(0).AddItem "June"
    cmbMonth(0).ItemData(cmbMonth(i).NewIndex) = 6
    cmbMonth(0).AddItem "July"
    cmbMonth(0).ItemData(cmbMonth(i).NewIndex) = 7
    cmbMonth(0).AddItem "August"
    cmbMonth(0).ItemData(cmbMonth(i).NewIndex) = 8
    cmbMonth(0).AddItem "September"
    cmbMonth(0).ItemData(cmbMonth(i).NewIndex) = 9
    cmbMonth(0).AddItem "October"
    cmbMonth(0).ItemData(cmbMonth(i).NewIndex) = 10
    cmbMonth(0).AddItem "November"
    cmbMonth(0).ItemData(cmbMonth(i).NewIndex) = 11
    cmbMonth(0).AddItem "December"
    cmbMonth(0).ItemData(cmbMonth(i).NewIndex) = 12
    cmbMonth(0).ListIndex = 0
    
    Call ChooseItem(cmbMonth(0), Month(Now))

End Sub

Private Sub Form_Load()
    Chk(0).Tag = frmStatements.cmbComp.ItemData(frmStatements.cmbComp.ListIndex)
End Sub
