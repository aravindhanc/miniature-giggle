VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form frmAddOffice 
   Caption         =   "Offices"
   ClientHeight    =   7545
   ClientLeft      =   555
   ClientTop       =   585
   ClientWidth     =   8595
   LinkTopic       =   "Form1"
   ScaleHeight     =   7545
   ScaleWidth      =   8595
   Begin VB.Frame fme 
      Caption         =   "From Email Address"
      Height          =   2175
      Index           =   3
      Left            =   480
      TabIndex        =   57
      Top             =   1200
      Visible         =   0   'False
      Width           =   6735
      Begin VB.CommandButton cmdDelete 
         Caption         =   "Delete"
         Height          =   375
         Left            =   4560
         TabIndex        =   61
         Top             =   720
         Width           =   1095
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "Add"
         Height          =   375
         Left            =   4560
         TabIndex        =   60
         Top             =   240
         Width           =   1095
      End
      Begin VB.TextBox txtNewEmail 
         Height          =   375
         Left            =   360
         TabIndex        =   59
         Top             =   240
         Width           =   4095
      End
      Begin VB.ListBox lstFromEmails 
         Height          =   1230
         Left            =   360
         TabIndex        =   58
         Top             =   720
         Width           =   4095
      End
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   7
      Left            =   1920
      MaxLength       =   20
      TabIndex        =   55
      Top             =   3960
      Width           =   2145
   End
   Begin VB.TextBox txtItem 
      Height          =   285
      Index           =   19
      Left            =   1920
      MaxLength       =   50
      TabIndex        =   53
      Top             =   4320
      Width           =   2175
   End
   Begin VB.Frame fme 
      Height          =   2175
      Index           =   1
      Left            =   480
      TabIndex        =   39
      Top             =   1200
      Visible         =   0   'False
      Width           =   6735
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   2
         Left            =   1200
         MaxLength       =   50
         TabIndex        =   3
         Top             =   360
         Width           =   3825
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   3
         Left            =   1200
         MaxLength       =   50
         TabIndex        =   4
         Top             =   675
         Width           =   3825
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   4
         Left            =   1200
         MaxLength       =   50
         TabIndex        =   5
         Top             =   990
         Width           =   3825
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   5
         Left            =   1200
         MaxLength       =   30
         TabIndex        =   6
         Top             =   1305
         Width           =   2745
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   6
         Left            =   5280
         MaxLength       =   10
         TabIndex        =   7
         Top             =   1305
         Width           =   1305
      End
      Begin VB.ComboBox cmbCountry 
         Height          =   315
         Left            =   1200
         Style           =   2  'Dropdown List
         TabIndex        =   8
         Top             =   1635
         Width           =   2775
      End
      Begin VB.ComboBox cmbState 
         Height          =   315
         Left            =   4800
         Style           =   2  'Dropdown List
         TabIndex        =   9
         Top             =   1635
         Width           =   1815
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Address 1:"
         Height          =   255
         Index           =   3
         Left            =   240
         TabIndex        =   47
         Top             =   390
         Width           =   855
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Address 2:"
         Height          =   255
         Index           =   4
         Left            =   240
         TabIndex        =   46
         Top             =   705
         Width           =   855
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Address 3:"
         Height          =   255
         Index           =   13
         Left            =   240
         TabIndex        =   45
         Top             =   1020
         Width           =   855
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&City:"
         Height          =   255
         Index           =   14
         Left            =   600
         TabIndex        =   44
         Top             =   1335
         Width           =   495
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&PostCode/Zip:"
         Height          =   255
         Index           =   15
         Left            =   4080
         TabIndex        =   43
         Top             =   1350
         Width           =   1095
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Country:"
         Height          =   255
         Index           =   16
         Left            =   360
         TabIndex        =   42
         Top             =   1695
         Width           =   735
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&State:"
         Height          =   255
         Index           =   17
         Left            =   4200
         TabIndex        =   41
         Top             =   1710
         Width           =   495
      End
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   18
      Left            =   4920
      MaxLength       =   20
      TabIndex        =   14
      Top             =   3600
      Width           =   2145
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   17
      Left            =   1920
      MaxLength       =   20
      TabIndex        =   13
      Top             =   3600
      Width           =   2145
   End
   Begin VB.Frame Frame3 
      Caption         =   "Bank  Details :"
      Height          =   2295
      Left            =   120
      TabIndex        =   29
      Top             =   4680
      Width           =   8295
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   13
         Left            =   1200
         MaxLength       =   50
         TabIndex        =   15
         Top             =   240
         Width           =   3825
      End
      Begin VB.CommandButton cmdAccounts 
         Caption         =   "&Bank Accounts"
         Height          =   350
         Index           =   0
         Left            =   6720
         TabIndex        =   23
         Top             =   1800
         Width           =   1455
      End
      Begin VB.ComboBox cmbBankState 
         Height          =   315
         Left            =   4920
         Style           =   2  'Dropdown List
         TabIndex        =   22
         Top             =   1800
         Width           =   1695
      End
      Begin VB.ComboBox cmbBankCountry 
         Height          =   315
         Left            =   1200
         Style           =   2  'Dropdown List
         TabIndex        =   21
         Top             =   1800
         Width           =   2775
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   12
         Left            =   5400
         MaxLength       =   10
         TabIndex        =   20
         Top             =   1440
         Width           =   1185
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   11
         Left            =   1200
         MaxLength       =   30
         TabIndex        =   19
         Top             =   1470
         Width           =   2865
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   10
         Left            =   1200
         MaxLength       =   50
         TabIndex        =   18
         Top             =   1150
         Width           =   3825
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   9
         Left            =   1200
         MaxLength       =   50
         TabIndex        =   17
         Top             =   840
         Width           =   3825
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   8
         Left            =   1200
         MaxLength       =   50
         TabIndex        =   16
         Top             =   530
         Width           =   3825
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Bank Name:"
         Height          =   255
         Index           =   19
         Left            =   120
         TabIndex        =   37
         Top             =   240
         Width           =   975
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&State:"
         Height          =   255
         Index           =   9
         Left            =   4320
         TabIndex        =   36
         Top             =   1800
         Width           =   495
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Country:"
         Height          =   255
         Index           =   10
         Left            =   360
         TabIndex        =   35
         Top             =   1800
         Width           =   735
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&PostCode/Zip:"
         Height          =   255
         Index           =   11
         Left            =   4200
         TabIndex        =   34
         Top             =   1470
         Width           =   1095
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&City:"
         Height          =   255
         Index           =   8
         Left            =   600
         TabIndex        =   33
         Top             =   1470
         Width           =   495
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Address 3:"
         Height          =   255
         Index           =   7
         Left            =   240
         TabIndex        =   32
         Top             =   1150
         Width           =   855
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Address 2:"
         Height          =   255
         Index           =   6
         Left            =   240
         TabIndex        =   31
         Top             =   840
         Width           =   855
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Address 1:"
         Height          =   255
         Index           =   5
         Left            =   240
         TabIndex        =   30
         Top             =   530
         Width           =   855
      End
   End
   Begin VB.ComboBox cmbCompany 
      Height          =   315
      Left            =   1320
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   120
      Width           =   3855
   End
   Begin VB.CommandButton btnCan 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   7320
      TabIndex        =   25
      Top             =   7080
      Width           =   1095
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "Save"
      Height          =   375
      Left            =   5400
      TabIndex        =   24
      Top             =   7080
      Width           =   1095
   End
   Begin VB.TextBox txtItem 
      Height          =   285
      Index           =   1
      Left            =   3480
      TabIndex        =   2
      Top             =   480
      Width           =   4305
   End
   Begin VB.TextBox txtItem 
      Height          =   285
      Index           =   0
      Left            =   1320
      TabIndex        =   1
      Top             =   480
      Width           =   615
   End
   Begin VB.Frame fme 
      Height          =   2175
      Index           =   2
      Left            =   480
      TabIndex        =   40
      Top             =   1200
      Width           =   6735
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   14
         Left            =   1320
         MaxLength       =   50
         TabIndex        =   10
         Top             =   240
         Width           =   3825
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   16
         Left            =   1320
         MaxLength       =   50
         TabIndex        =   12
         Top             =   960
         Width           =   3825
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   15
         Left            =   1320
         MaxLength       =   50
         TabIndex        =   11
         Top             =   600
         Width           =   3825
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Address 1:"
         Height          =   255
         Index           =   21
         Left            =   360
         TabIndex        =   50
         Top             =   270
         Width           =   855
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Address 2:"
         Height          =   255
         Index           =   20
         Left            =   360
         TabIndex        =   49
         Top             =   630
         Width           =   855
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Address 3:"
         Height          =   255
         Index           =   12
         Left            =   360
         TabIndex        =   48
         Top             =   990
         Width           =   855
      End
   End
   Begin MSComctlLib.TabStrip TabStrip 
      Height          =   2655
      Left            =   240
      TabIndex        =   38
      Top             =   840
      Width           =   7215
      _ExtentX        =   12726
      _ExtentY        =   4683
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   3
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Location Address"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Postal Address"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "From Email Address"
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Tax #:"
      Height          =   255
      Index           =   18
      Left            =   1320
      TabIndex        =   56
      Top             =   3975
      Width           =   495
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Fax Server Address:"
      Height          =   285
      Index           =   24
      Left            =   240
      TabIndex        =   54
      Top             =   4320
      Width           =   1575
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Fax #:"
      Height          =   255
      Index           =   23
      Left            =   4200
      TabIndex        =   52
      Top             =   3615
      Width           =   495
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Phone #:"
      Height          =   255
      Index           =   22
      Left            =   1080
      TabIndex        =   51
      Top             =   3615
      Width           =   735
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Company:"
      Height          =   255
      Index           =   2
      Left            =   360
      TabIndex        =   28
      Top             =   120
      Width           =   855
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Office Name:"
      Height          =   255
      Index           =   1
      Left            =   2160
      TabIndex        =   27
      Top             =   480
      Width           =   1095
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Office#:"
      Height          =   255
      Index           =   0
      Left            =   480
      TabIndex        =   26
      Top             =   510
      Width           =   735
   End
End
Attribute VB_Name = "frmAddOffice"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.
Dim Loading As Integer
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
' KT 30/6/15 - APP-2501 - Cannot save an office file if the name contains an apostrophe
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub btnCan_Click()

    Unload Me

End Sub

Private Sub btnOK_Click()
Dim txtSQL$
Dim x As Integer
Dim country_id As Integer
Dim state_id As Integer
Dim bank_country_id As Integer
Dim bank_state_id As Integer

    If cmbCompany.ListIndex < -1 Then
        Call MsgBox("A Company must be selected.", vbExclamation, GetAppTitle)
        cmbCompany.SetFocus
        Exit Sub
    End If
    If Len(Trim(txtItem(1).Text)) <= 0 Then
        Call MsgBox("Office Name must be entered.", vbExclamation, GetAppTitle)
        txtItem(1).SetFocus
        Exit Sub
    End If
       
    'Set country_id
    If cmbCountry.ListIndex > -1 Then
        country_id = Format(cmbCountry.ItemData(cmbCountry.ListIndex))
    Else
        country_id = Format(0)
    End If
    
    'Set state_id
    If cmbState.ListIndex > -1 Then
        state_id = Format(cmbState.ItemData(cmbState.ListIndex))
    Else
        state_id = Format(0)
    End If
    
    'Set bank_country_id
    If cmbBankCountry.ListIndex > -1 Then
        bank_country_id = Format(cmbBankCountry.ItemData(cmbBankCountry.ListIndex))
    Else
        bank_country_id = Format(0)
    End If
    
    'Set bank_state_id
    If cmbBankState.ListIndex > -1 Then
        bank_state_id = Format(cmbBankState.ItemData(cmbBankState.ListIndex))
    Else
        bank_state_id = Format(0)
    End If
    
    ' KT 30/6/15 - APP-2501 - Cannot save an office file if the name contains an apostrophe
    If gMODIFY Then
        'gMODIFY record
        txtSQL$ = "UPDATE office SET office_name = '" & FixQuote(Trim(txtItem(1).Text)) & "', address1 = '" & FixQuote(Trim(txtItem(2).Text)) & "', address2 = '" & FixQuote(Trim(txtItem(3).Text)) & "', address3 = '" & FixQuote(Trim(txtItem(4).Text)) & "', city = '" & FixQuote(Trim(txtItem(5).Text)) & "', zip = '" & Trim(txtItem(6).Text) & "', country_id = " & country_id & ", state_id = " & state_id & ", phone = '" & Trim(txtItem(17).Text) & "', fax = '" & Trim(txtItem(18).Text) & "', post_address1 = '" & FixQuote(Trim(txtItem(14).Text)) & "', post_address2 = '" & FixQuote(Trim(txtItem(15).Text)) & "', post_address3 = '" & FixQuote(Trim(txtItem(16).Text)) & "'"
        txtSQL$ = txtSQL$ & ", abn_vat = '" & Trim$(txtItem(7).Text) & "', bank_name = '" & FixQuote(Trim(txtItem(13).Text)) & "', bank_address1 = '" & FixQuote(Trim(txtItem(8).Text)) & "', bank_address2 = '" & FixQuote(Trim(txtItem(9).Text)) & "', bank_address3 = '" & FixQuote(Trim(txtItem(10).Text)) & "', bank_city = '" & FixQuote(Trim(txtItem(11).Text)) & "', bank_zip = '" & Trim(txtItem(12).Text) & "', bank_state_id = " & bank_state_id & ", bank_country_id = " & bank_country_id & ", fax_address = '" & Trim(txtItem(19).Text) & "' WHERE company_code = " & cmbCompany.ItemData(cmbCompany.ListIndex) & " AND office_id = " & txtItem(0).Text
    Else
        'add new record
        txtSQL$ = "INSERT INTO office (company_code, office_id, office_name, address1, address2, address3, city, zip, country_id, state_id, phone, fax, post_address1, post_address2, post_address3, abn_vat, bank_name, bank_address1, bank_address2, bank_address3, bank_city, bank_zip, bank_country_id, bank_state_id, fax_address)"
        txtSQL$ = txtSQL$ & " VALUES (" & cmbCompany.ItemData(cmbCompany.ListIndex) & "," & txtItem(0).Text & ", '" & FixQuote(Trim(txtItem(1).Text)) & "', '" & FixQuote(Trim(txtItem(2).Text)) & "', '" & FixQuote(Trim(txtItem(3).Text)) & "', '" & FixQuote(Trim(txtItem(4).Text)) & "', '" & Trim(txtItem(5).Text) & "', '" & Trim(txtItem(6).Text) & "', " & country_id & ", " & state_id & ", '" & Trim(txtItem(17).Text) & "', '" & Trim(txtItem(18).Text) & "',"
        txtSQL$ = txtSQL$ & "'" & FixQuote(Trim$(txtItem(14).Text)) & "', '" & FixQuote(Trim(txtItem(15).Text)) & "', '" & FixQuote(Trim(txtItem(16).Text)) & "', '" & FixQuote(Trim(txtItem(7).Text)) & "', '" & FixQuote(Trim(txtItem(13).Text)) & "', '" & FixQuote(Trim(txtItem(8).Text)) & "', '" & FixQuote(Trim(txtItem(9).Text)) & "', '" & FixQuote(Trim(txtItem(10).Text)) & "', '" & Trim(txtItem(11).Text) & "', '" & Trim(txtItem(12).Text) & "', " & bank_country_id & ", " & bank_state_id & ", '" & Trim(txtItem(19).Text) & "')"
    End If
    If ATTEMPT(0, TRANSACTION, txtSQL$, True) > 0 Then
        MsgBox "Your data has been successfully saved", vbOKOnly, GetAppTitle
        gCHANGE = True
        Unload Me
    End If

End Sub


Private Sub cmbBankCountry_Click()
Dim txtSQL$
    If Loading Then Exit Sub
    
    txtSQL$ = "SELECT state_id, state_name FROM state WHERE country_id = " & cmbBankCountry.ItemData(cmbBankCountry.ListIndex) & " ORDER BY state_name"
    Call LoadBox(cmbBankState, txtSQL$, 0)

End Sub

Private Sub cmbCountry_Click()
Dim txtSQL$
    If Loading Then Exit Sub
    
    txtSQL$ = "SELECT state_id, state_name FROM state WHERE country_id = " & cmbCountry.ItemData(cmbCountry.ListIndex) & " ORDER BY state_name"
    Call LoadBox(cmbState, txtSQL$, 0)
    
End Sub

Private Sub cmdAccounts_Click(Index As Integer)
    frmOfficeBankAccts.Show vbModal
End Sub

Private Sub cmdAdd_Click()

    Dim txtSQL  As String
    
    txtSQL = "Insert into office_from_emails (office_id, fromemail) values (" & Val(Trim(txtItem(0).Text)) & " , '" & FixQuote(Trim$(txtNewEmail)) & "')"
    If ATTEMPT(0, TRANSACTION, txtSQL, True) > 0 Then
        ' Reload the email address so that we can get the UniqueKey to store as the index to the list box
        LoadFromEmailAddress
        txtNewEmail.Text = ""
    End If
    
End Sub

Private Sub cmdDelete_Click()

    Dim txtSQL  As String
    
    If lstFromEmails.ListIndex > -1 Then
        txtSQL = "Delete from office_from_emails where office_id = " & Val(Trim(txtItem(0).Text)) & " and FromEmail = '" & FixQuote(Trim$(lstFromEmails.List(lstFromEmails.ListIndex))) & "'"
        If ATTEMPT(0, TRANSACTION, txtSQL, True) > 0 Then
            ' Reload the email address so that we can get the UniqueKey to store as the index to the list box
            LoadFromEmailAddress
        End If
    Else
        MsgBox "You have to select an Email Address to delete", vbExclamation
    End If
End Sub

Private Sub Form_Load()
Dim txtSQL$

    'Load company combo boxes
    txtSQL$ = "SELECT company_code, company_name FROM company ORDER BY company_name"
    Call LoadBox(cmbCompany, txtSQL$, 0)
    'Load country combo boxes
    txtSQL$ = "SELECT country_id, country_name FROM country ORDER BY country_name"
    Call LoadBox(cmbCountry, txtSQL$, 0)
    Call LoadBox(cmbBankCountry, txtSQL$, 0)
    
    'setup tab strip control for addresses
    fme(1).enabled = True
    fme(1).Visible = True
    fme(2).enabled = False
    fme(2).Visible = False
    fme(3).enabled = False
    fme(3).Visible = False

    fme(1).ZOrder 0
    
    Call InitForm(Me)
    
    
End Sub

Private Sub LoadFromEmailAddress()

    Dim txtSQL  As String
    
    lstFromEmails.clear
    cmdAdd.enabled = False
    cmdDelete.enabled = False
    
    txtSQL = "Select * from office_from_emails where office_Id = " & Val(Trim(txtItem(0).Text))
    If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
        Do Until RECSET(0).EOF
            lstFromEmails.AddItem RECSET(0)("FromEmail")
            RECSET(0).MoveNext
        Loop
    End If

End Sub
Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub lstFromEmails_Click()

    If lstFromEmails.ListIndex > -1 Then
        cmdDelete.enabled = True
    Else
        cmdDelete.enabled = False
    End If
    
End Sub

Private Sub tabStrip_Click()
Dim x As Integer

    fme(TabStrip.SelectedItem.Index).ZOrder 0
    For x = 1 To 3
        If x = TabStrip.SelectedItem.Index Then
            fme(x).enabled = True
            fme(x).Visible = True
        Else
            fme(x).enabled = False
            fme(x).Visible = False
        End If
    Next x
     
    If TabStrip.SelectedItem.Index = 3 Then
        LoadFromEmailAddress
    End If
    
End Sub

Private Sub txtitem_Change(Index As Integer)
    
    btnOK.enabled = True

End Sub

Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)
    
    If Index = 5 Or Index = 6 Or Index = 11 Or Index = 12 Then
       'change keystroke to uppercase
        KeyAscii = Asc(UCase(Chr(KeyAscii)))
    End If
    
    If KeyAscii = 13 Then
        KeyAscii = 0        'turn off bell
        Call btnOK_Click
        Exit Sub
    End If
         

End Sub


Private Sub txtNewEmail_Change()

    If Len(Trim$(txtNewEmail.Text)) = 0 Then
        cmdAdd.enabled = False
    Else
        cmdAdd.enabled = True
    End If
    
End Sub
