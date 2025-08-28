VERSION 5.00
Begin VB.Form frmAddCustExtTourDet 
   Caption         =   "Add Customer Extranet Tour Details"
   ClientHeight    =   5205
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7035
   LinkTopic       =   "Form1"
   ScaleHeight     =   5205
   ScaleWidth      =   7035
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdMain 
      Caption         =   "Cancel"
      Height          =   375
      Index           =   1
      Left            =   5520
      TabIndex        =   18
      Top             =   4560
      Width           =   1215
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Save"
      Height          =   375
      Index           =   0
      Left            =   5520
      TabIndex        =   17
      Top             =   4080
      Width           =   1215
   End
   Begin VB.TextBox txtItem 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1680
      TabIndex        =   0
      Top             =   360
      Width           =   5175
   End
   Begin VB.ComboBox cmbBrand 
      Height          =   315
      Left            =   1680
      TabIndex        =   1
      Text            =   "cmbBrand"
      Top             =   990
      Width           =   3615
   End
   Begin VB.ComboBox cmbDept 
      Height          =   315
      Left            =   1680
      TabIndex        =   10
      Text            =   "cmbDept"
      Top             =   4560
      Width           =   2895
   End
   Begin VB.ComboBox cmbOffice 
      Height          =   315
      Left            =   1680
      TabIndex        =   9
      Text            =   "cmbOffice"
      Top             =   4080
      Width           =   2895
   End
   Begin VB.ComboBox cmbCurr 
      Height          =   315
      Left            =   1680
      TabIndex        =   8
      Text            =   "cmbCurr"
      Top             =   3600
      Width           =   1695
   End
   Begin VB.ComboBox cmbTourClass 
      Height          =   315
      Left            =   1680
      TabIndex        =   4
      Text            =   "cmbTourClass"
      Top             =   2430
      Width           =   3615
   End
   Begin VB.ComboBox cmbTourMkt 
      Height          =   315
      Left            =   1680
      TabIndex        =   3
      Text            =   "cmbTourMkt"
      Top             =   1950
      Width           =   3615
   End
   Begin VB.ComboBox cmbPckgType 
      Height          =   315
      Left            =   1680
      TabIndex        =   2
      Text            =   "cmbPckgType"
      Top             =   1470
      Width           =   3615
   End
   Begin VB.Label lbl 
      Caption         =   "Extranet Options:"
      Height          =   255
      Index           =   12
      Left            =   240
      TabIndex        =   16
      Top             =   3120
      Width           =   3015
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000005&
      X1              =   0
      X2              =   6960
      Y1              =   3015
      Y2              =   3015
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000003&
      X1              =   0
      X2              =   6960
      Y1              =   3000
      Y2              =   3000
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Customer:"
      Height          =   255
      Index           =   11
      Left            =   720
      TabIndex        =   15
      Top             =   375
      Width           =   855
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Brand:"
      Height          =   315
      Index           =   0
      Left            =   0
      TabIndex        =   14
      Top             =   990
      Width           =   1575
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Department:"
      Height          =   255
      Index           =   10
      Left            =   0
      TabIndex        =   13
      Top             =   4590
      Width           =   1575
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Office:"
      Height          =   255
      Index           =   9
      Left            =   0
      TabIndex        =   12
      Top             =   4110
      Width           =   1575
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Currency:"
      Height          =   255
      Index           =   8
      Left            =   0
      TabIndex        =   11
      Top             =   3630
      Width           =   1575
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Tour Classification:"
      Height          =   255
      Index           =   3
      Left            =   0
      TabIndex        =   7
      Top             =   2460
      Width           =   1575
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Tour Market:"
      Height          =   255
      Index           =   2
      Left            =   0
      TabIndex        =   6
      Top             =   1980
      Width           =   1575
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Package Type:"
      Height          =   255
      Index           =   1
      Left            =   0
      TabIndex        =   5
      Top             =   1500
      Width           =   1575
   End
End
Attribute VB_Name = "frmAddCustExtTourDet"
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
    
Private Sub cmbOffice_Click()
Dim txtSQL$
    
    If Loading Then Exit Sub
       
    txtSQL$ = "SELECT DISTINCT department_id, department FROM department, office WHERE department.office_id = office.office_id AND office.office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " ORDER BY department"
    Call LoadBox(cmbDept, txtSQL$, 0)
    
End Sub

Private Sub cmdMain_Click(Index As Integer)
Dim txtSQL$
Dim iBrandType As Integer, iPackType As Integer, iTourMarket As Integer, iTourClass As Integer


    Select Case Index
    Case 0: 'Save

        If cmbBrand.ListIndex < 0 Then
            Call MsgBox("Brand must be selected.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        If cmbPckgType.ListIndex < 0 Then
            Call MsgBox("Package Type must be selected.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        If cmbTourMkt.ListIndex < 0 Then
            Call MsgBox("Tour Market must be selected.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        If cmbTourClass.ListIndex < 0 Then
            Call MsgBox("Tour Classification must be selected.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        If cmbCurr.ListIndex < 0 Then
            Call MsgBox("Currency Type must be selected.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        If cmbOffice.ListIndex < 0 Then
            Call MsgBox("Office must be selected.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        If cmbDept.ListIndex < 0 Then
            Call MsgBox("Department must be selected.", vbExclamation, GetAppTitle)
            Exit Sub
        End If

        'Validate Brand Type
        If Trim$(cmbBrand.Text) = vALL Then
            iBrandType = 0
        Else
            iBrandType = cmbBrand.ItemData(cmbBrand.ListIndex)
        End If
    
        'Validate Package Type
        If Trim$(cmbPckgType.Text) = vALL Then
            iPackType = 0
        Else
            iPackType = cmbPckgType.ItemData(cmbPckgType.ListIndex)
        End If
      
        'Validate Tour Market Type
        If Trim$(cmbTourMkt.Text) = vALL Then
            iTourMarket = 0
        Else
            iTourMarket = cmbTourMkt.ItemData(cmbTourMkt.ListIndex)
        End If
        
        'Validate Tour Classification Type
        If Trim$(cmbTourClass.Text) = vALL Then
            iTourClass = 0
        Else
            iTourClass = cmbTourClass.ItemData(cmbTourClass.ListIndex)
        End If
              
        'Add Mode
        If frmAddCustExtTourDet.Tag = "A" Then
        'include customer_id
            txtSQL$ = "INSERT INTO cust_tour_currency(customer_id, brand_id, pckg_type, tour_market_id, tour_classification_id,   "
            txtSQL$ = txtSQL$ & " office_id, department_id, sale_curr)"
            txtSQL$ = txtSQL$ & " VALUES (" & Me.txtItem.Tag & ", "
            txtSQL$ = txtSQL$ & iBrandType & ", " & iPackType & ", " & iTourMarket & ", " & iTourClass & ","
             txtSQL$ = txtSQL$ & cmbOffice.ItemData(cmbOffice.ListIndex) & ",  " & cmbDept.ItemData(cmbDept.ListIndex) & ", '" & cmbCurr.List(cmbCurr.ListIndex) & "' )"
        Else    'Modify Mode
            txtSQL$ = "UPDATE cust_tour_currency SET "
            txtSQL$ = txtSQL$ & " brand_id = " & iBrandType & ", pckg_type = " & iPackType & ", tour_market_id = " & iTourMarket & ", tour_classification_id = " & iTourClass & ","
            txtSQL$ = txtSQL$ & " office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & ", department_id = " & cmbDept.ItemData(cmbDept.ListIndex) & ", sale_curr = '" & cmbCurr.List(cmbCurr.ListIndex) & "'"
            txtSQL$ = txtSQL$ & " WHERE brand_id = " & cmbBrand.Tag & " AND pckg_type = " & cmbPckgType.Tag & " AND tour_market_id = " & cmbTourMkt.Tag & " AND tour_classification_id = " & cmbTourClass.Tag
            txtSQL$ = txtSQL$ & " AND customer_id = " & txtItem.Tag
        End If
        
        If ATTEMPT(0, TRANSACTION, txtSQL$, True) > 0 Then
            MsgBox "You data has been successfully saved", vbOKOnly, GetAppTitle
        End If
        
        Unload Me
        
    Case 1: 'Cancel
        Unload Me
        
    End Select
    

End Sub

Private Sub Form_Activate()
Dim txtSQL$

    If Len(txtItem.Tag) > 0 Then
        txtSQL$ = "SELECT name FROM customer WHERE customer_id = " & txtItem.Tag
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            txtItem.Text = RECSET(0)("name")
        End If
    End If
    
    Dim i As Integer
    
    'Modify Mode
    If frmAddCustExtTourDet.Tag = "M" Then
        Call ChooseItem(cmbBrand, cmbBrand.Tag)
        Call ChooseItem(cmbPckgType, cmbPckgType.Tag)
        Call ChooseItem(cmbTourMkt, cmbTourMkt.Tag)
        Call ChooseItem(cmbTourClass, cmbTourClass.Tag)
        Call ChooseItem(cmbOffice, Val(cmbOffice.Tag))
        Call ChooseItem(cmbDept, Val(cmbDept.Tag))
        Do While i < cmbCurr.ListCount
            If cmbCurr.List(i) = cmbCurr.Tag Then
                cmbCurr.ListIndex = i
                Exit Do
            End If
            i = i + 1
        Loop
    End If
    
    
End Sub

Private Sub Form_Load()
Dim txtSQL$
    
    Loading = True
    'initialise comboboxes
    
    cmbBrand.clear
    cmbPckgType.clear
    cmbTourMkt.clear
    cmbTourClass.clear
    
    cmbCurr.clear
    cmbOffice.clear
    cmbDept.clear
    
    'Load Package Brands
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE id > 0 And type = 'BRAND TYPE' ORDER BY description"
    Call LoadBox_wText(cmbBrand, txtSQL$, 0, vALL)
    
    'Load Package Types (except sub-packages)
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE id > 1 And type = 'PACKAGE TYPE' ORDER BY description"
    Call LoadBox_wText(cmbPckgType, txtSQL$, 0, vALL)
    
    'Load Package Tour Market Types
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE id > 0 And type = 'TOUR MARKET TYPE' ORDER BY description"
    Call LoadBox_wText(cmbTourMkt, txtSQL$, 0, vALL)
    
    'Load Package Tour Classification Types
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE id > 0 And type = 'TOUR CLASSIFICATION TYPE' ORDER BY description"
    Call LoadBox_wText(cmbTourClass, txtSQL$, 0, vALL)

    'Load Currencies
    txtSQL$ = "SELECT DISTINCT 0, currency_code FROM dbo.curr (nolock) ORDER BY currency_code"
    Call LoadBox(cmbCurr, txtSQL$, 0)
    
    'Load Offices
    txtSQL$ = "SELECT office_id, office_name FROM dbo.office (nolock) ORDER BY office_name"
    Call LoadBox(cmbOffice, txtSQL$, 0)
    
    'Load Departments
    cmbDept.clear
    txtSQL$ = "SELECT DISTINCT department_id, department FROM dbo.department (nolock) WHERE department.office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " ORDER BY department"    'kc mod 142
    Call LoadBox(cmbDept, txtSQL$, 0)    'kc mod 142

    Loading = False

    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub
