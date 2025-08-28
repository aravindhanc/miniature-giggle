VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Begin VB.Form frmAddMSGTemplate 
   Caption         =   "Message Template"
   ClientHeight    =   9360
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   11325
   LinkTopic       =   "Form1"
   ScaleHeight     =   9360
   ScaleMode       =   0  'User
   ScaleWidth      =   14874.63
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraInvoice 
      Height          =   2955
      Index           =   0
      Left            =   360
      TabIndex        =   21
      Top             =   5400
      Width           =   10695
      Begin VB.ListBox lstOffice 
         Columns         =   2
         Height          =   2535
         Left            =   150
         Style           =   1  'Checkbox
         TabIndex        =   22
         Top             =   255
         Width           =   10395
      End
   End
   Begin VB.ComboBox lstNotationCode 
      Height          =   315
      Left            =   1680
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   720
      Width           =   4098
   End
   Begin VB.TextBox txtCode 
      Enabled         =   0   'False
      Height          =   315
      Left            =   7560
      TabIndex        =   7
      Top             =   1200
      Width           =   615
   End
   Begin VB.TextBox txtSort 
      Height          =   315
      Left            =   5160
      TabIndex        =   4
      Top             =   240
      Width           =   615
   End
   Begin VB.Frame Frame2 
      Caption         =   "Active Date"
      Height          =   855
      Left            =   6240
      TabIndex        =   14
      Top             =   190
      Width           =   4935
      Begin MSComCtl2.DTPicker dtBookingDate 
         Height          =   285
         Index           =   0
         Left            =   720
         TabIndex        =   5
         Top             =   360
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   503
         _Version        =   393216
         Format          =   86048769
         CurrentDate     =   41451
      End
      Begin MSComCtl2.DTPicker dtBookingDate 
         Height          =   285
         Index           =   1
         Left            =   3000
         TabIndex        =   6
         Top             =   360
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   503
         _Version        =   393216
         Format          =   86048769
         CurrentDate     =   41451
      End
      Begin VB.Label Label5 
         Caption         =   "End:"
         Height          =   255
         Left            =   2520
         TabIndex        =   18
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label Label6 
         Caption         =   "Start:"
         Height          =   255
         Left            =   240
         TabIndex        =   16
         Top             =   360
         Width           =   1335
      End
   End
   Begin VB.TextBox txtTemplateType 
      Enabled         =   0   'False
      Height          =   315
      Left            =   1680
      TabIndex        =   3
      Top             =   240
      Width           =   2655
   End
   Begin VB.TextBox txtDescription 
      Height          =   3015
      Left            =   240
      MaxLength       =   3000
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   2
      Top             =   1560
      Width           =   10935
   End
   Begin VB.TextBox txtName 
      Height          =   315
      Left            =   1680
      MaxLength       =   35
      TabIndex        =   0
      Top             =   720
      Width           =   4095
   End
   Begin VB.CommandButton btnSave 
      Caption         =   "Save"
      Height          =   375
      Left            =   8760
      TabIndex        =   17
      Top             =   8760
      Width           =   1095
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   10080
      TabIndex        =   15
      Top             =   8760
      Width           =   1095
   End
   Begin VB.Frame fraInvoice 
      Height          =   2955
      Index           =   1
      Left            =   360
      TabIndex        =   23
      Top             =   5400
      Width           =   10695
      Begin VB.ListBox lstDepartment 
         Columns         =   2
         Height          =   2535
         Left            =   150
         Style           =   1  'Checkbox
         TabIndex        =   24
         Top             =   255
         Width           =   10395
      End
   End
   Begin MSComctlLib.TabStrip tabInvoice 
      Height          =   3615
      Left            =   240
      TabIndex        =   13
      Top             =   4920
      Width           =   10935
      _ExtentX        =   19288
      _ExtentY        =   6376
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   2
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Office"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Department"
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin VB.Label lblShowWarning 
      Caption         =   "Show Warning:"
      Height          =   255
      Left            =   9480
      TabIndex        =   27
      Top             =   1200
      Width           =   1215
   End
   Begin MSForms.CheckBox chkShowWarning 
      Height          =   255
      Left            =   10800
      TabIndex        =   26
      Top             =   1200
      Width           =   255
      VariousPropertyBits=   738199579
      BackColor       =   -2147483633
      ForeColor       =   -2147483630
      DisplayStyle    =   4
      Size            =   "450;450"
      Value           =   "0"
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label lblCharCount 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "3000 character(s) remaining."
      Height          =   255
      Left            =   6000
      TabIndex        =   25
      Top             =   4680
      Width           =   5175
   End
   Begin VB.Label lblCode 
      Caption         =   "Notation Code:"
      Height          =   255
      Left            =   6360
      TabIndex        =   20
      Top             =   1200
      Width           =   1335
   End
   Begin VB.Label Label1 
      Caption         =   "Order:"
      Height          =   255
      Left            =   4680
      TabIndex        =   19
      Top             =   240
      Width           =   615
   End
   Begin VB.Label Label2 
      Caption         =   "Template Type:"
      Height          =   375
      Left            =   240
      TabIndex        =   12
      Top             =   240
      Width           =   2055
   End
   Begin MSForms.CheckBox chkClose 
      Height          =   255
      Left            =   8880
      TabIndex        =   9
      Top             =   1200
      Width           =   615
      BackColor       =   -2147483633
      ForeColor       =   -2147483630
      DisplayStyle    =   4
      Size            =   "1085;450"
      Value           =   "0"
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label lblClose 
      Caption         =   "Open:"
      Height          =   255
      Left            =   8400
      TabIndex        =   8
      Top             =   1200
      Width           =   615
   End
   Begin VB.Label lblDescription 
      Caption         =   "Template:"
      Height          =   375
      Left            =   240
      TabIndex        =   11
      Top             =   1200
      Width           =   2175
   End
   Begin VB.Label lblName 
      Caption         =   "Name:"
      Height          =   255
      Left            =   240
      TabIndex        =   10
      Top             =   720
      Width           =   1455
   End
End
Attribute VB_Name = "frmAddMSGTemplate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' APP-1252 KT 20/11/14 - Message Template Maintenance Action Notes add warning flag
Dim Loading                     As Integer
Dim Callfrm                     As Form
Dim save_flag                   As Boolean
Dim action_notes                As Boolean
Public lFormHeight              As Long
Public lFormWidth               As Long

Private Sub lstNotationCode_Click()
    txtName.Text = lstNotationCode.Text
    txtCode.Text = lstNotationCode.ItemData(lstNotationCode.ListIndex)
End Sub

Private Sub lstOffice_Click()

    Call ToggleSelectAll(lstOffice)

End Sub

Private Sub lstDepartment_Click()

    Call ToggleSelectAll(lstDepartment)

End Sub

Private Sub tabInvoice_Click()

        fraInvoice(tabInvoice.SelectedItem.Index - 1).ZOrder 0
        
End Sub

Private Sub txtDescription_Change()
    lblCharCount.Caption = (txtDescription.MaxLength - Len(txtDescription.Text)) & " character(s) remaining."
End Sub

Private Sub txtSort_KeyPress(KeyAscii As Integer)
    If KeyAscii = 32 Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtCode_KeyPress(KeyAscii As Integer)
    If KeyAscii = 32 Then
        KeyAscii = 0
    End If
End Sub

Private Sub btnCancel_Click()

    Unload Me
    
End Sub

Private Sub btnSave_Click()

    Dim errMessage
    Dim txtSQL$
    Dim booking_office As String, booking_department As String
    
    txtSQL$ = "SELECT COUNT(template_id) FROM message_template where type = '" & txtTemplateType.Text & "' AND [sort] = " & txtSort.Text
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        If Not ((RECSET(0)(0) = 0) Or (RECSET(0)(0) = 1 And gMODIFY)) Then
            errMessage = errMessage & "- Order# [" & txtSort.Text & "] already exists" & vbCrLf
        End If
    End If
    If Len(txtName.Text) = 0 Then
        errMessage = errMessage & "- Enter name" & vbCrLf
    ElseIf AllCaps(txtName.Text) And Not action_notes Then
        errMessage = errMessage & "- Template name cannot be all capital " & vbCrLf
    End If
    If Len(txtSort.Text) = 0 Then
        errMessage = errMessage & "- Enter order" & vbCrLf
    End If
    If Len(txtDescription.Text) = 0 Then
        'errMessage = errMessage & "- Enter template" & vbCrLf
        txtDescription.Text = ""
    End If
    If dtBookingDate(0).Value > dtBookingDate(1).Value Then
        errMessage = errMessage & "- Booking date range" & vbCrLf
    End If
    If action_notes Then
        If Len(txtCode.Text) = 0 Then
            errMessage = errMessage & "- Enter notation code" & vbCrLf
        End If
    End If
    If Len(errMessage) > 0 Then
        errMessage = "Please check the following error:" & vbCrLf & vbCrLf & errMessage
        Call MsgBox(errMessage, vbExclamation, GetAppTitle)
        Exit Sub
    End If
    booking_office = GetListItems(lstOffice)
    booking_department = GetListItems(lstDepartment)
    If gMODIFY Then
        txtSQL$ = "UPDATE message_template SET " & _
                    " [name] = '" & FixQuote(txtName.Text) & "'," & _
                    " [description] = '" & FixQuote(txtDescription.Text) & "'," & _
                    " [sort] = " & txtSort.Text & ", " & _
                    " [start_date] = '" & FixQuote(dtBookingDate(0).Value) & "'," & _
                    " [end_date] = '" & FixQuote(dtBookingDate(1).Value) & "'," & _
                    " [user3] = '" & booking_office & "'," & _
                    " [user4] = '" & booking_department & "'"
        If action_notes Then
            txtSQL$ = txtSQL$ & " ,[user1] = '" & chkClose.Value & "'"
            txtSQL$ = txtSQL$ & " ,[user2] = '" & txtCode.Text & "'"
            txtSQL$ = txtSQL$ & " ,[user5] = '" & chkShowWarning.Value & "'"
        End If
        txtSQL$ = txtSQL$ & " WHERE [template_id] = " & Me.Tag
    Else
        txtSQL$ = "INSERT INTO message_template ([type], [name], [description], [sort], [start_date], [end_date], [user3], [User4], [user1], [User2],[User5]) VALUES(" & _
                    " '" & FixQuote(txtTemplateType.Text) & "'," & _
                    " '" & FixQuote(txtName.Text) & "'," & _
                    " '" & FixQuote(txtDescription.Text) & "'," & _
                    txtSort.Text & "," & _
                    " '" & FixQuote(dtBookingDate(0).Value) & "'," & _
                    " '" & FixQuote(dtBookingDate(1).Value) & "'," & _
                    " '" & FixQuote(booking_office) & "'," & _
                    " '" & FixQuote(booking_department) & "'"
        If action_notes Then
            txtSQL$ = txtSQL$ & " , '" & chkClose.Value & "'"
            txtSQL$ = txtSQL$ & " , '" & txtCode.Text & "'"
            txtSQL$ = txtSQL$ & " , '" & chkShowWarning.Value & "')"
        Else
            txtSQL$ = txtSQL$ & " , 'False'"
            txtSQL$ = txtSQL$ & " , '0'"
            txtSQL$ = txtSQL$ & " , '0')"
        End If
    End If
    'MsgBox txtSQL$
    
    gDB.BeginTrans
    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
        gDB.RollbackTrans
        Exit Sub
    End If
    gDB.CommitTrans
            
    If save_flag = False Then
        Call MsgBox("Your data has been successfully Saved.", vbExclamation, GetAppTitle)
    Else
        save_flag = False
    End If
    gCHANGE = True
    
    Unload Me

End Sub

Private Sub Form_Activate()

    Dim txtSQL$
    Dim booking_office As String, booking_department As String
    
    If txtTemplateType.Text = "Invoice Templates" Then
        lblClose.Visible = False
        lblShowWarning.Visible = False
        chkClose.Visible = False
        chkShowWarning.Visible = False
        lblCode.Visible = False
        txtCode.Visible = False
        action_notes = False
    Else
        lblClose.Visible = True
        lblShowWarning.Visible = True
        chkClose.Visible = True
        chkShowWarning.Visible = True
        lblCode.Visible = True
        txtCode.Visible = True
        action_notes = True
    End If
    
    If Loading Then
        If gMODIFY Then
            save_flag = False
            txtSQL$ = "SELECT * FROM message_template (nolock) WHERE [template_id] = " & Me.Tag
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                txtName.Text = RECSET(0)("name")
                txtDescription.Text = RECSET(0)("description")
                txtSort.Text = RECSET(0)("sort")
                dtBookingDate(0).Value = RECSET(0)("start_date")
                dtBookingDate(1).Value = RECSET(0)("end_date")
                If action_notes Then
                    If Not IsNull(RECSET(0)("user1")) Then
                        chkClose.Value = (RECSET(0)("user1") = "True")
                    End If
                    If Not IsNull(RECSET(0)("user2")) Then
                        txtCode.Text = RECSET(0)("user2")
                    End If
                    If Not IsNull(RECSET(0)("user5")) Then
                        chkShowWarning.Value = (RECSET(0)("user5") = "True")
                    End If
                End If
                booking_office = RECSET(0)("user3")
                booking_department = RECSET(0)("user4")
            End If
            txtName.enabled = (Not action_notes)
        Else
            txtSQL$ = "SELECT (ISNULL(MAX([sort]),0) + 10) as [new_sort], (ISNULL(MAX(convert(int, user2)), 0) + 1) as [new_code] FROM message_template where type = '" & txtTemplateType.Text & "'"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                txtSort.Text = RECSET(0)("new_sort")
                txtCode.Text = "0" 'RECSET(0)("new_code")
            Else
                txtSort.Text = "10"
                txtCode.Text = "0"
            End If
            booking_office = "0"
            booking_department = "0"
        End If
        Call SelectListItems(lstOffice, booking_office)
        Call SelectListItems(lstDepartment, booking_department)
        lstNotationCode.Visible = (action_notes And Not gMODIFY)
        Loading = False
    End If

End Sub

Private Sub Form_Load()
Dim txtSQL$
    
    Set Callfrm = Screen.ActiveForm
    Loading = True
    
    'Load Notation Code
    txtSQL$ = "SELECT id, description FROM dbo.lookup WHERE type = 'NOTATION CATEGORY' AND id NOT IN (0, 8, 15) AND id NOT IN (SELECT convert(int, user2) FROM message_template WHERE [type] = 'Action Notes') ORDER BY description"
    Call LoadBox_wText(lstNotationCode, txtSQL$, 0, "")
    
    'Load Booking Office
    txtSQL$ = "SELECT office_id, office_name FROM dbo.office (nolock) ORDER BY office_name"
    Call LoadBox_wText(lstOffice, txtSQL$, 0, vALL)
            
    'Load Booking Department
    txtSQL$ = "SELECT department_id, department FROM dbo.department (nolock) WHERE office_id IN (" & GetListItems(lstOffice) & ") ORDER BY department"
    Call LoadBox_wText(lstDepartment, txtSQL$, 0, vALL)

    Call InitForm(Me)

End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Function AllCaps(stringToCheck As String) As Boolean

    AllCaps = StrComp(stringToCheck, UCase(stringToCheck), vbBinaryCompare) = 0
    
End Function

Private Function BuildDependencyQuery(lstParent As ListBox, strFieldName As String) As String
Dim strValues As String

    BuildDependencyQuery = ""
    strValues = GetListItems(lstParent)
    If Len(strValues) = 0 Then
        BuildDependencyQuery = " AND " & strFieldName & " IN ('')"
    ElseIf strValues <> "0" Then
        BuildDependencyQuery = " AND " & strFieldName & " IN (" & strValues & ")"
    End If
End Function

Private Sub CheckDependencies(lstParent As ListBox)
Dim txtSQL$
Dim strValues As String
Dim lstDependant As ListBox

    If Not Loading Then
        Select Case lstParent.Name
                                          
        Case "lstOffice":
            Set lstDependant = lstDepartment
            txtSQL$ = BuildDependencyQuery(lstOffice, "department.office_id")
            If Len(txtSQL$) > 0 Then
                txtSQL$ = " WHERE" & mId(txtSQL$, 5)
            End If
            txtSQL$ = "SELECT department_id, office_name + ' - ' + department FROM dbo.department LEFT JOIN dbo.office ON department.office_id = office.office_id" & _
                txtSQL$ & " ORDER BY office_name, department"
                
        End Select
        
        If Not lstDependant Is Nothing Then
            Call LoadBox_wText(lstDependant, txtSQL$, 0, vALL)
            lstDependant.Selected(0) = True
            lstDependant.Refresh
            Call CheckDependencies(lstDependant)
        End If
    End If
End Sub

Private Function GetListItems(lstValues As ListBox) As String

    Dim strReturn As String
    Dim i As Integer
    strReturn = ""
    If lstValues.ListCount > 0 Then
        If lstValues.Selected(0) Then
            strReturn = "0"
        Else
            For i = 1 To lstValues.ListCount - 1
                If lstValues.Selected(i) Then
                    strReturn = strReturn & lstValues.ItemData(i) & ","
                End If
            Next i
            If Len(strReturn) > 0 Then
                strReturn = Left(strReturn, Len(strReturn) - 1)
            Else
                strReturn = "0"
            End If
        End If
    End If
    GetListItems = strReturn
    
End Function

Private Sub SelectListItems(lstValues As ListBox, strItems As String)

    Dim i As Integer, j As Integer
    Dim aryItems() As String
    If Len(strItems) > 0 And lstValues.ListCount > 0 Then
        If strItems = "0" Then
            lstValues.Selected(0) = True
        Else
            Loading = True
            lstValues.Selected(0) = False
            aryItems = Split(strItems, ",")
            For i = 1 To lstValues.ListCount - 1
                lstValues.Selected(i) = False
                For j = 0 To UBound(aryItems)
                    If lstValues.ItemData(i) = aryItems(j) Then
                        lstValues.Selected(i) = True
                        Exit For
                    End If
                Next j
            Next i
            Loading = False
        End If
    End If
    Call CheckDependencies(lstValues)
    
End Sub

Private Sub ToggleSelectAll(lstValues As ListBox)

    Dim i As Integer
    If Not Loading Then
        Loading = True
        If lstValues.ListIndex = 0 Then
            For i = 1 To lstValues.ListCount - 1
                lstValues.Selected(i) = lstValues.Selected(0)
            Next i
            lstValues.ListIndex = 0
        Else
            lstValues.Selected(0) = False
        End If
        Loading = False
    End If
    lstValues.Refresh
    Call CheckDependencies(lstValues)
    
End Sub
