VERSION 5.00
Begin VB.Form frmUsr 
   Caption         =   "Users"
   ClientHeight    =   8730
   ClientLeft      =   2325
   ClientTop       =   870
   ClientWidth     =   6750
   ClipControls    =   0   'False
   ForeColor       =   &H80000008&
   Icon            =   "Frmusr.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   8730
   ScaleWidth      =   6750
   Begin VB.CheckBox chkDisabled 
      Caption         =   "Show Disabled Users"
      Height          =   255
      Left            =   1320
      TabIndex        =   14
      Top             =   1800
      Width           =   1935
   End
   Begin VB.TextBox txtLName 
      Height          =   285
      Left            =   1320
      TabIndex        =   13
      ToolTipText     =   "Double-click to erase selection"
      Top             =   1440
      Width           =   3375
   End
   Begin VB.ComboBox cmbComp 
      Height          =   315
      Left            =   1320
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   120
      Width           =   4095
   End
   Begin VB.ComboBox cmbOffice 
      Height          =   315
      Left            =   1320
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   480
      Width           =   4095
   End
   Begin VB.ComboBox cmbDept 
      Height          =   315
      Left            =   1320
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   840
      Width           =   4095
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Modify ..."
      Height          =   375
      Index           =   2
      Left            =   4320
      TabIndex        =   6
      Top             =   8280
      Width           =   975
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Delete"
      Height          =   375
      Index           =   1
      Left            =   2640
      TabIndex        =   5
      Top             =   8280
      Width           =   975
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Add ..."
      Height          =   375
      Index           =   0
      Left            =   840
      TabIndex        =   4
      Top             =   8280
      Width           =   975
   End
   Begin VB.CommandButton btnMain 
      Caption         =   "Close"
      Height          =   375
      Index           =   0
      Left            =   5520
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   120
      Width           =   1095
   End
   Begin VB.ListBox lstUsr 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00800000&
      Height          =   5520
      Left            =   120
      TabIndex        =   3
      Top             =   2640
      Width           =   6555
   End
   Begin VB.Label Label1 
      Caption         =   "or"
      Height          =   255
      Left            =   2640
      TabIndex        =   15
      Top             =   1200
      Width           =   255
   End
   Begin VB.Line Line3 
      BorderColor     =   &H80000005&
      X1              =   120
      X2              =   6720
      Y1              =   2160
      Y2              =   2160
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Last Name:"
      Height          =   255
      Index           =   1
      Left            =   0
      TabIndex        =   12
      Top             =   1440
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Caption         =   "Company:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   18
      Left            =   0
      TabIndex        =   11
      Top             =   120
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Department:"
      Height          =   255
      Index           =   27
      Left            =   0
      TabIndex        =   10
      Top             =   840
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Office:"
      Height          =   255
      Index           =   26
      Left            =   120
      TabIndex        =   9
      Top             =   480
      Width           =   855
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   0
      X2              =   6480
      Y1              =   15
      Y2              =   15
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   6720
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Select a User:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   8
      Top             =   2280
      Width           =   1335
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   0
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Edit"
      Index           =   1
      Visible         =   0   'False
      Begin VB.Menu edtmnu 
         Caption         =   "&Copy"
         Index           =   0
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   2
      Begin VB.Menu optmnu 
         Caption         =   "&Add ..."
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Delete"
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Modify ..."
         Index           =   2
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu optmnu 
         Caption         =   "Reset &Password"
         Index           =   4
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Sales Rep(Assign Territories)"
         Index           =   5
      End
      Begin VB.Menu optmnu 
         Caption         =   "Add Login to TRAINING database"
         Enabled         =   0   'False
         Index           =   7
         Visible         =   0   'False
      End
      Begin VB.Menu optmnu 
         Caption         =   "Add Login to DEVELOPMENT database"
         Enabled         =   0   'False
         Index           =   8
         Visible         =   0   'False
      End
   End
End
Attribute VB_Name = "frmUsr"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading         As Boolean
Dim cmbUserLoad     As Boolean
Dim txtSQL$
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long


Private Sub btnMain_click(Index As Integer)
    Call flemnu_Click(Index)
End Sub
Private Sub btnsel_Click(Index As Integer)
    Call optmnu_Click(Index)
End Sub

Private Sub chkDisabled_Click()
    If Len(Trim(Me.txtLName)) > 0 Then
        LoadUsersByName
    Else
        LoadUsers
    End If
End Sub

Private Sub cmbComp_Click()
    If Not Loading Then
        cmbUserLoad = False
        Me.txtLName = ""
        Me.cmbDept.clear
        Me.cmbOffice.clear
        Me.lstUsr.clear
        LoadOffices
    End If
End Sub
Private Sub cmbOffice_Click()
    If Not Loading Then
        cmbUserLoad = False
        Me.txtLName = ""
        Me.lstUsr.clear
        Me.cmbDept.clear
        LoadDepartments
    End If
End Sub
Private Sub cmbDept_Click()
    If Not Loading Then
        cmbUserLoad = False
        Me.txtLName = ""
        Me.lstUsr.clear
        LoadUsers
    End If
End Sub
Private Sub flemnu_Click(Index As Integer)
    Select Case Index
        Case 0:   'exit
            Unload Me
    End Select
End Sub
Private Sub Form_Activate()
    If mId$(Me.Tag, 3, 1) = "Y" Then
        Me.btnSel(1).enabled = True
    Else
        Me.btnSel(1).enabled = False
    End If
    If mId$(Me.Tag, 2, 1) = "Y" Then
        Me.btnSel(0).enabled = True
        Me.btnSel(2).enabled = True
    Else
        Me.btnSel(0).enabled = False
        Me.btnSel(2).enabled = False
    End If
End Sub
Private Sub Form_Load()
    Loading = True
    cmbUserLoad = True
    Me.cmbDept.clear
    Me.cmbOffice.clear
    Me.lstUsr.clear
    With Me.cmbComp
        .clear
        txtSQL$ = "SELECT company_code, company_name " & _
            "FROM dbo.company (nolock) ORDER BY company_code"
        Call LoadBox(Me.cmbComp, txtSQL$, 0)
        If .ListCount = 1 Then
            .ListIndex = 0
            LoadOffices
        End If
    End With
    Loading = False
    
    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub lstUsr_DblClick()
    Call btnsel_Click(2)
End Sub
Private Sub optmnu_Click(Index As Integer)
    Dim i As Integer
         
    Select Case Index
    Case 0:   'add
        If mId$(Me.Tag, 2, 1) = "Y" Then
            gMODIFY = False
            LoadVBForm frmAddUsr
            frmAddUsr.Tag = Me.Tag
            frmAddUsr.Caption = "Add " & frmAddUsr.Caption
            frmAddUsr.Show vbModal
            LoadUsers
            Unload frmAddUsr
            Set frmAddUsr = Nothing
        End If
    Case 1:   'delete
        If mId$(Me.Tag, 3, 1) = "Y" Then
            If lstUsr.ListIndex > -1 Then
                If MsgBox("Are you sure you want to DELETE all of the information for " & vbCrLf & Chr(9) & lstUsr.List(lstUsr.ListIndex) & " ?", vbYesNo + vbQuestion, GetAppTitle) = vbYes Then
                    MsgBox "Well you can't. " & _
                        vbCrLf & vbCrLf & _
                        "Turn on the disabled flag instead.", _
                        vbCritical, GetAppTitle
                    If 1 = 2 Then
                        'Delete users record
                        'Note: The file "Users" contains a trigger which will delete records from the files "User_Territories", "user_brands", "user_product_types", "user_tour_markets", "user_tour_classifications"
                        txtSQL$ = "DELETE FROM dbo.users WHERE usr_id = '" & FixQuote(Trim$(Left$(lstUsr.List(lstUsr.ListIndex), InStr(lstUsr.List(lstUsr.ListIndex), "=") - 1))) & "'"
                        If ATTEMPT(0, TRANSACTION, txtSQL$, False) >= 0 Then
                            Call cmbDept_Click
                        End If
                    End If
                End If
            End If
        End If
    Case 2:   'modify
        If mId$(Me.Tag, 2, 1) = "Y" Then
            If lstUsr.ListIndex > -1 Then
                gMODIFY = True
                LoadVBForm frmAddUsr
                frmAddUsr.Caption = "Modify " & frmAddUsr.Caption
                frmAddUsr.Tag = Trim$(Left$(lstUsr.List(lstUsr.ListIndex), InStr(lstUsr.List(lstUsr.ListIndex), "=") - 1))
                frmAddUsr.Show vbModal, Me
                LoadUsers
                Unload frmAddUsr
                Set frmAddUsr = Nothing
            End If
        End If
    Case 4:         'Change Password
        If mId$(Me.Tag, 2, 1) = "Y" Then
            If lstUsr.ListIndex > -1 Then
                'Reset password for this user AND Update the last date of password change
                txtSQL$ = "UPDATE dbo.users SET odyssey_password = EncryptByPassPhrase('" & gEncryptionPhrase1 & "', '" & gDefaultPassword & "'), pass_chg_date = '" & Now & "' WHERE usr_id = '" & FixQuote(Trim$(Left$(lstUsr.List(lstUsr.ListIndex), InStr(lstUsr.List(lstUsr.ListIndex), "=") - 1))) & "'"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) >= 0 Then
                    Call MsgBox("Password for user " & Trim$(Left$(lstUsr.List(lstUsr.ListIndex), InStr(lstUsr.List(lstUsr.ListIndex), "=") - 1)) & " has been reset to the word '" & gDefaultPassword & "'.", vbExclamation, GetAppTitle)
                Else
                    Call MsgBox("Password cannot be changed for user " & Trim$(Left$(lstUsr.List(lstUsr.ListIndex), InStr(lstUsr.List(lstUsr.ListIndex), "=") - 1)) & ". Please Try Again.", vbExclamation, GetAppTitle)
                End If
            End If
        End If
    Case 5:         'Assign Territories
        If mId$(Me.Tag, 2, 1) = "Y" Then
            If lstUsr.ListIndex > -1 Then
                gMODIFY = True
                LoadVBForm frmAddUsr
                frmAddUsr.Tag = Trim$(Left$(lstUsr.List(lstUsr.ListIndex), InStr(lstUsr.List(lstUsr.ListIndex), "=") - 1))
                frmAddUsr.Caption = "Assign Sales Territories To Users"
                frmAddUsr.usrFme.enabled = False
                
                frmAddUsr.TabStrip1.Visible = True
                frmAddUsr.lstTerritories.Visible = True
                frmAddUsr.lstBrands.Visible = True
                frmAddUsr.lstProductTypes.Visible = True
                frmAddUsr.lstTourClassifications.Visible = True
                frmAddUsr.lstTourMarkets.Visible = True
        
                frmAddUsr.Show vbModal
                Unload frmAddUsr
                Set frmAddUsr = Nothing
            End If
        End If
    Case 7:   'Add login to TRAINING database
    
        '**DISABLED**
        
        'Add login
        'txtSQL$ = "exec dbo.usp_mass_copy_db_logins 'ODYSSEY_TEST', 1, '" & FixQuote(Trim$(Left$(lstUsr.List(lstUsr.ListIndex), InStr(lstUsr.List(lstUsr.ListIndex), "=") - 1))) & "'"
        'If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        '    Call MsgBox("Login has been added to the TRAINING database.", vbExclamation, GetAppTitle)
        '    Call MsgBox("NOTE : security tables need to be copied across separately.", vbExclamation, GetAppTitle)
        'Else
        '    Call MsgBox("UNSUCCESSFUL. Login has NOT been added to the TRAINING database.", vbExclamation, GetAppTitle)
        'End If
    
    Case 8:   'Add login to DEVELOPMENT database
    
        '**DISABLED**
        
        'Add login
        'txtSQL$ = "exec dbo.usp_mass_copy_db_logins 'ODYSSEY_DEV', 1, '" & FixQuote(Trim$(Left$(lstUsr.List(lstUsr.ListIndex), InStr(lstUsr.List(lstUsr.ListIndex), "=") - 1))) & "'"
        'If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
        '    Call MsgBox("Login has been added to the DEVELOPMENT database.", vbExclamation, GetAppTitle)
        '    Call MsgBox("NOTE : security tables need to be copied across separately.", vbExclamation, GetAppTitle)
        'Else
        '    Call MsgBox("UNSUCCESSFUL. Login has NOT been added to the DEVELOPMENT database.", vbExclamation, GetAppTitle)
        'End If
    End Select
    
End Sub
Private Sub txtLName_Change()
    Me.lstUsr.clear
    If Len(Me.txtLName.Text) > 0 Then
        LoadUsersByName
    End If
End Sub
Private Sub txtLName_DblClick()
    Me.txtLName = ""
End Sub
Private Sub txtLName_KeyPress(KeyAscii As Integer)
    KeyAscii = cv.UCaseAscii(KeyAscii)
End Sub
Private Sub LoadOffices()
    If Me.cmbComp.ListIndex > -1 Then
        txtSQL$ = "SELECT office_id, office_name " & _
                "FROM dbo.office (nolock) where company_code = " & _
                cmbComp.ItemData(cmbComp.ListIndex) & _
                " ORDER BY office_name"
        Call LoadBox(cmbOffice, txtSQL$, 0)
    End If
End Sub
Private Sub LoadDepartments()
    Me.cmbDept.clear
    If Me.cmbOffice.ListCount > 0 Then
        txtSQL$ = "select department_id,department " & _
                "from dbo.department (nolock) " & _
                "where office_id=" & Me.cmbOffice.ItemData(Me.cmbOffice.ListIndex) & _
                " order by department"
        LoadBox_wText Me.cmbDept, txtSQL$, 0, vALL
    End If
End Sub
Private Sub LoadUsers()
    txtSQL$ = ""
    If cmbUserLoad Then
        LoadUsersByName
    Else
        If cmbDept.ListIndex > -1 Then
            If cmbDept.ItemData(cmbDept.ListIndex) = 0 Then
                txtSQL$ = "SELECT distinct 0, username = case when disabled = 0 then usr_id + ' = ' + usr_name else usr_id + ' = ' + usr_name + ' (DISABLED)' end " & _
                    "FROM dbo.vw_UserDepartments WHERE office_id = " & _
                    cmbOffice.ItemData(cmbOffice.ListIndex)
                    If chkDisabled.Value = vbUnchecked Then
                        txtSQL$ = txtSQL$ & " AND disabled = 0"
                    End If
                    txtSQL$ = txtSQL$ & " ORDER BY username"
            Else
                If Me.cmbOffice.ListIndex > -1 Then
                    txtSQL$ = "SELECT distinct 0, username = case when disabled = 0 then usr_id + ' = ' + usr_name else usr_id + ' = ' + usr_name + ' (DISABLED)' end " & _
                        "FROM dbo.vw_UserDepartments WHERE office_id = " & _
                        cmbOffice.ItemData(cmbOffice.ListIndex) & _
                        " AND department_id = " & _
                        cmbDept.ItemData(cmbDept.ListIndex)
                    If chkDisabled.Value = vbUnchecked Then
                        txtSQL$ = txtSQL$ & " AND disabled = 0"
                    End If
                    txtSQL$ = txtSQL$ & " ORDER BY username"
                End If
            End If
        End If
    End If
    If Len(txtSQL$) > 0 Then Call LoadBox(lstUsr, txtSQL$, 0)
End Sub
Private Sub LoadUsersByName()
    Dim x       As String
    x = ""
    Me.lstUsr.clear
    cmbUserLoad = False
    If Len(Me.txtLName.Text) > 0 Then
        x = Me.txtLName.Text & "%"
        txtSQL$ = "SELECT 0, username = case when disabled = 0 then usr_id + ' = ' + isnull(first_name, '') + ' ' + last_name else usr_id + ' = ' + isnull(first_name, '') + ' ' + last_name + ' (DISABLED)' end " & _
                "FROM dbo.users_view WHERE last_name like '" & FixQuote(x) & "'"
        If chkDisabled.Value = vbUnchecked Then
            txtSQL$ = txtSQL$ & " AND disabled = 0"
        End If
        txtSQL$ = txtSQL$ & " ORDER BY usr_id"
        Call LoadBox(lstUsr, txtSQL$, 0)
        cmbUserLoad = True
    End If
End Sub

