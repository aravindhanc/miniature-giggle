VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmOpOffice 
   Caption         =   "Operational Office"
   ClientHeight    =   5670
   ClientLeft      =   75
   ClientTop       =   405
   ClientWidth     =   7455
   LinkTopic       =   "Form1"
   ScaleHeight     =   5670
   ScaleWidth      =   7455
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command1 
      Caption         =   "Close"
      Height          =   375
      Left            =   5520
      TabIndex        =   7
      Top             =   360
      Width           =   1335
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid grdOffice 
      Height          =   3975
      Left            =   120
      TabIndex        =   6
      Top             =   1560
      Width           =   7215
      _ExtentX        =   12726
      _ExtentY        =   7011
      _Version        =   393216
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.ComboBox cmbDept 
      Height          =   315
      Left            =   1440
      TabIndex        =   2
      Text            =   "cmbDept"
      Top             =   960
      Width           =   2055
   End
   Begin VB.ComboBox cmbOffice 
      Height          =   315
      Left            =   1440
      TabIndex        =   1
      Text            =   "cmbOffice"
      Top             =   600
      Width           =   2055
   End
   Begin VB.ComboBox cmbCompany 
      Height          =   315
      Left            =   1440
      TabIndex        =   0
      Text            =   "cmbCompany"
      Top             =   240
      Width           =   2055
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000005&
      X1              =   0
      X2              =   7440
      Y1              =   1335
      Y2              =   1335
   End
   Begin VB.Line Line1 
      BorderColor     =   &H8000000C&
      X1              =   0
      X2              =   7440
      Y1              =   1320
      Y2              =   1320
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Department:"
      Height          =   255
      Index           =   2
      Left            =   240
      TabIndex        =   5
      Top             =   960
      Width           =   1095
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Office:"
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   4
      Top             =   600
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Company:"
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   3
      Top             =   240
      Width           =   1095
   End
End
Attribute VB_Name = "frmOpOffice"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Integer

Private Sub cmbCompany_Click()
    Dim txtSQL$
    If Not Loading Then
        txtSQL$ = "SELECT office_id, office_name FROM office, company WHERE office.company_code = company.company_code AND office.company_code = " & cmbCompany.ItemData(cmbCompany.ListIndex) & " ORDER BY office_name"
        Call LoadBox(cmbOffice, txtSQL$, 0)
    End If
End Sub

Private Sub cmbOffice_Click()
    Dim txtSQL$
    If Not Loading Then
        txtSQL$ = "SELECT department_id, department FROM department, office WHERE department.office_id = office.office_id AND department.office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " ORDER BY department"
        Call LoadBox(cmbDept, txtSQL$, 0)
    End If
End Sub

Private Sub Form_Activate()
    Dim txtSQL$
    txtSQL$ = "SELECT company_code, office_id, department_id FROM users WHERE usr_id = '" & FixQuote(gUSRID) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        Call ChooseItem(cmbCompany, RECSET(0)("company_code"))
        Call ChooseItem(cmbOffice, RECSET(0)("office_id"))
        
        txtSQL$ = "SELECT department_id, department FROM department, office WHERE department.office_id = office.office_id AND department.office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " ORDER BY department"
        Call LoadBox(cmbDept, txtSQL$, 0)
        Call ChooseItem(cmbDept, RECSET(0)("department_id"))
    End If
    
End Sub

Private Sub Form_Load()
Dim txtSQL$

    Loading = True
    txtSQL$ = "SELECT users.company_code, company_name FROM company, users WHERE company.company_code = users.company_code AND usr_id = '" & FixQuote(gUSRID) & "' ORDER BY company_name"
    Call LoadBox(cmbCompany, txtSQL$, 0)
    
    txtSQL$ = "SELECT office_id, office_name FROM office, company WHERE office.company_code = company.company_code AND office.company_code = " & cmbCompany.ItemData(cmbCompany.ListIndex) & " ORDER BY office_name"
    Call LoadBox(cmbOffice, txtSQL$, 0)
    
    txtSQL$ = "SELECT department_id, department FROM department, office WHERE department.office_id = office.office_id AND department.office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " ORDER BY department"
    Call LoadBox(cmbDept, txtSQL$, 0)
    
End Sub


