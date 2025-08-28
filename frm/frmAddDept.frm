VERSION 5.00
Begin VB.Form frmAddDept 
   Caption         =   "Department"
   ClientHeight    =   5580
   ClientLeft      =   75
   ClientTop       =   405
   ClientWidth     =   6585
   LinkTopic       =   "Form1"
   ScaleHeight     =   5580
   ScaleWidth      =   6585
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtItem 
      Height          =   285
      Index           =   12
      Left            =   4920
      TabIndex        =   34
      Top             =   4065
      Width           =   1575
   End
   Begin VB.TextBox txtItem 
      Height          =   285
      Index           =   11
      Left            =   1680
      TabIndex        =   32
      Top             =   4065
      Width           =   2175
   End
   Begin VB.TextBox txtItem 
      Height          =   285
      Index           =   10
      Left            =   1680
      MaxLength       =   50
      TabIndex        =   30
      Top             =   3720
      Width           =   3615
   End
   Begin VB.ComboBox cmbOffice 
      Height          =   315
      Left            =   1680
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   750
      Width           =   3135
   End
   Begin VB.ComboBox cmbCompany 
      Height          =   315
      Left            =   1680
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   420
      Width           =   3135
   End
   Begin VB.TextBox txtItem 
      Height          =   285
      Index           =   9
      Left            =   1680
      MaxLength       =   20
      TabIndex        =   13
      Top             =   4800
      Width           =   3615
   End
   Begin VB.TextBox txtItem 
      Height          =   285
      Index           =   8
      Left            =   1680
      MaxLength       =   20
      TabIndex        =   12
      Top             =   4440
      Width           =   3615
   End
   Begin VB.TextBox txtItem 
      Height          =   285
      Index           =   7
      Left            =   1680
      MaxLength       =   50
      TabIndex        =   11
      Top             =   3360
      Width           =   3615
   End
   Begin VB.TextBox txtItem 
      Height          =   285
      Index           =   5
      Left            =   1680
      MaxLength       =   30
      TabIndex        =   7
      Top             =   2640
      Width           =   2055
   End
   Begin VB.ComboBox cmbCountry 
      Height          =   315
      Left            =   1680
      Style           =   2  'Dropdown List
      TabIndex        =   9
      Top             =   3000
      Width           =   2175
   End
   Begin VB.TextBox txtItem 
      Height          =   285
      Index           =   6
      Left            =   4920
      MaxLength       =   10
      TabIndex        =   8
      Top             =   2640
      Width           =   1455
   End
   Begin VB.ComboBox cmbState 
      Height          =   315
      Left            =   4440
      Style           =   2  'Dropdown List
      TabIndex        =   10
      Top             =   3000
      Width           =   1935
   End
   Begin VB.TextBox txtItem 
      Height          =   285
      Index           =   4
      Left            =   1680
      MaxLength       =   50
      TabIndex        =   6
      Top             =   2280
      Width           =   3615
   End
   Begin VB.TextBox txtItem 
      Height          =   285
      Index           =   3
      Left            =   1680
      MaxLength       =   50
      TabIndex        =   5
      Top             =   1920
      Width           =   3615
   End
   Begin VB.TextBox txtItem 
      Height          =   285
      Index           =   2
      Left            =   1680
      MaxLength       =   50
      TabIndex        =   4
      Top             =   1560
      Width           =   3615
   End
   Begin VB.CommandButton btnCan 
      Caption         =   "Close"
      Height          =   375
      Left            =   3360
      TabIndex        =   15
      Top             =   5160
      Width           =   1335
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "Save"
      Height          =   375
      Left            =   1920
      TabIndex        =   14
      Top             =   5160
      Width           =   1335
   End
   Begin VB.TextBox txtItem 
      Height          =   285
      Index           =   1
      Left            =   1680
      MaxLength       =   50
      TabIndex        =   3
      Top             =   1080
      Width           =   3615
   End
   Begin VB.TextBox txtItem 
      Height          =   285
      Index           =   0
      Left            =   1680
      TabIndex        =   0
      Top             =   120
      Width           =   855
   End
   Begin VB.Label Label14 
      Alignment       =   1  'Right Justify
      Caption         =   "SQL Profile:"
      Height          =   255
      Left            =   3720
      TabIndex        =   35
      Top             =   4080
      Width           =   1095
   End
   Begin VB.Label Label13 
      Alignment       =   1  'Right Justify
      Caption         =   "Internal Conf Email:"
      Height          =   255
      Left            =   0
      TabIndex        =   33
      Top             =   4080
      Width           =   1575
   End
   Begin VB.Label Label12 
      Alignment       =   1  'Right Justify
      Caption         =   "Online Email Link:"
      Height          =   255
      Left            =   120
      TabIndex        =   31
      Top             =   3720
      Width           =   1455
   End
   Begin VB.Label Label11 
      Alignment       =   1  'Right Justify
      Caption         =   "Company:"
      Height          =   255
      Left            =   360
      TabIndex        =   29
      Top             =   435
      Width           =   1215
   End
   Begin VB.Label Label10 
      Alignment       =   1  'Right Justify
      Caption         =   "Fax:"
      Height          =   255
      Left            =   360
      TabIndex        =   28
      Top             =   4800
      Width           =   1215
   End
   Begin VB.Label Label9 
      Alignment       =   1  'Right Justify
      Caption         =   "Phone:"
      Height          =   255
      Left            =   360
      TabIndex        =   27
      Top             =   4440
      Width           =   1215
   End
   Begin VB.Label Label8 
      Alignment       =   1  'Right Justify
      Caption         =   "Email:"
      Height          =   255
      Left            =   360
      TabIndex        =   26
      Top             =   3360
      Width           =   1215
   End
   Begin VB.Label Label7 
      Alignment       =   1  'Right Justify
      Caption         =   "City:"
      Height          =   255
      Left            =   360
      TabIndex        =   25
      Top             =   2640
      Width           =   1215
   End
   Begin VB.Label Label6 
      Alignment       =   1  'Right Justify
      Caption         =   "Country:"
      Height          =   255
      Left            =   360
      TabIndex        =   24
      Top             =   3000
      Width           =   1215
   End
   Begin VB.Label Label5 
      Alignment       =   1  'Right Justify
      Caption         =   "Post Code:"
      Height          =   255
      Left            =   3840
      TabIndex        =   23
      Top             =   2640
      Width           =   855
   End
   Begin VB.Label Label4 
      Alignment       =   1  'Right Justify
      Caption         =   "State:"
      Height          =   255
      Left            =   3120
      TabIndex        =   22
      Top             =   3000
      Width           =   1215
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      Caption         =   "Address 3:"
      Height          =   255
      Left            =   360
      TabIndex        =   21
      Top             =   2280
      Width           =   1215
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      Caption         =   "Address 2:"
      Height          =   255
      Left            =   360
      TabIndex        =   20
      Top             =   1920
      Width           =   1215
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Address 1:"
      Height          =   255
      Left            =   360
      TabIndex        =   19
      Top             =   1560
      Width           =   1215
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000005&
      X1              =   0
      X2              =   6480
      Y1              =   1455
      Y2              =   1455
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000003&
      X1              =   6480
      X2              =   0
      Y1              =   1440
      Y2              =   1440
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Department Name:"
      Height          =   375
      Index           =   2
      Left            =   0
      TabIndex        =   18
      Top             =   1050
      Width           =   1575
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Office:"
      Height          =   255
      Index           =   0
      Left            =   0
      TabIndex        =   17
      Top             =   720
      Width           =   1575
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Dept#:"
      Height          =   255
      Index           =   1
      Left            =   360
      TabIndex        =   16
      Top             =   120
      Width           =   1215
   End
End
Attribute VB_Name = "frmAddDept"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.
Dim txtSQL$

' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub btnCan_Click()

    Unload Me

End Sub

Private Sub btnOK_Click()
Dim i           As Integer
Dim sCountry    As Integer
Dim sState      As Integer


    For i = 0 To 1
        If Len(Trim$(txtItem(i).Text)) <= 0 Then
            Call MsgBox("Enter all necessary data before Saving.", vbExclamation, GetAppTitle)
            txtItem(i).SetFocus
            Exit Sub
        End If
    Next i
    txtItem(1).Text = FixQuote(txtItem(1).Text)
    
'kc save all combo boxes
        If cmbCountry.ListIndex > -1 Then
            sCountry = Format(cmbCountry.ItemData(cmbCountry.ListIndex))
        Else
            sCountry = Format(0)
        End If
       
        If cmbState.ListIndex > -1 Then
            sState = Format(cmbState.ItemData(cmbState.ListIndex))
        Else
            sState = Format(0)
        End If
    
    If gMODIFY Then
        'gMODIFY records
        txtSQL$ = "UPDATE department SET department = '" & txtItem(1).Text & "', address_1 = '" & txtItem(2).Text & "', address_2 = '" & txtItem(3).Text & "',address_3 = '" & txtItem(4).Text & "', city = '" & Trim(txtItem(5).Text) & "', zip = '" & txtItem(6).Text & "', email = '" & txtItem(7).Text & "', phone = '" & txtItem(8).Text & "', fax = '" & txtItem(9).Text & "', email_display = '" & txtItem(10).Text & "', internal_email = '" & txtItem(11).Text & "', internal_profile = '" & txtItem(12).Text & "', state_id = '" & sState & "', country_id = '" & sCountry & "' WHERE department_id = " & txtItem(0).Text & " AND office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex)
    Else
        'add new records from grid
        txtSQL$ = "INSERT INTO department (office_id, department_id, department, address_1, address_2, address_3, city, zip, email, phone, fax, email_display, internal_email, internal_profile, state_id, country_id) values (" & cmbOffice.ItemData(cmbOffice.ListIndex) & ", " & txtItem(0).Text & ",'" & txtItem(1).Text & "', '" & txtItem(2).Text & "', '" & txtItem(3).Text & "', '" & txtItem(4).Text & "','" & txtItem(5).Text & "', '" & txtItem(6).Text & "', '" & txtItem(7).Text & "', '" & txtItem(8).Text & "', '" & txtItem(9).Text & "', '" & txtItem(10).Text & "', '" & txtItem(11).Text & "', '" & txtItem(12).Text & "', '" & sState & "', '" & sCountry & "')"
    End If
    
    If ATTEMPT(0, TRANSACTION, txtSQL$, False) >= 0 Then
        If gMODIFY Then
            For i = 1 To 1
                frmDept!grdDept.col = i
                frmDept!grdDept.Text = txtItem(i).Text
            Next i
        End If
        gCHANGE = True
        Unload Me
    End If

End Sub
Private Sub cmbCompany_Click()
    txtSQL$ = "SELECT office_id, office_name FROM office, company WHERE office.company_code = company.company_code  AND company.company_code = " & frmAddDept!cmbCompany.ItemData(frmAddDept!cmbCompany.ListIndex) & " ORDER BY office_name"
    Call LoadBox(cmbOffice, txtSQL$, 0)
End Sub
Private Sub cmbCountry_Click()
    
    cmbState.clear
    If cmbCountry.ListIndex > 0 Then
        txtSQL$ = "SELECT state_id, state_name FROM state WHERE country_id = " & cmbCountry.ItemData(cmbCountry.ListIndex) & " ORDER BY state_name"
        Call LoadBox(cmbState, txtSQL$, 0)
    End If

End Sub

Private Sub Form_Activate()
Dim i As Integer
Const FLDS As Integer = 12
    If gMODIFY Then
        txtSQL$ = "SELECT department_id, department, address_1, address_2, address_3, city, zip, email, phone, fax, email_display, internal_email, internal_profile, state_id, country_id FROM department WHERE department_id = " & txtItem(0).Text
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            For i = 0 To FLDS
                If vb6IsNull(RECSET(0).fields(i).Value) Then
                    txtItem(i).Text = ""
                Else
                    txtItem(i).Text = Trim(RECSET(0).fields(i).Value)
                End If
            Next i
            If Not vb6IsNull(RECSET(0)("country_id")) Then
                Call ChooseItem(cmbCountry, RECSET(0)("country_id"))
            End If
            If Not vb6IsNull(RECSET(0)("state_id")) Then
                Call ChooseItem(cmbState, RECSET(0)("state_id"))
            End If
        End If
    End If
    
End Sub

Private Sub Form_Load()

    txtSQL$ = "select company_code, company_name from company ORDER BY company_name"
    Call LoadBox(cmbCompany, txtSQL$, 0)
        
    txtSQL$ = "select office_id, office_name from office where office.company_code = " & cmbCompany.ItemData(cmbCompany.ListIndex) & " order by office_name"
    Call LoadBox(cmbOffice, txtSQL$, 0)
    
    txtSQL$ = "SELECT country_id, country_name FROM country ORDER by country_name"
    Call LoadBox_wText(cmbCountry, txtSQL$, 0, " ")
    
    Call InitForm(Me)
    
End Sub



Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub txtitem_Change(Index As Integer)
    
    btnOK.enabled = True

End Sub
Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)
    
    If Index = 5 Or Index = 6 Then
       'change keystroke to uppercase
        KeyAscii = cv.UCaseAscii(KeyAscii)
    End If

    If KeyAscii = 13 Then
        KeyAscii = 0        'turn off bell
        Call btnOK_Click
        Exit Sub
    End If

End Sub


