VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form frmQantasLoyaltyItemInclusionModify 
   Caption         =   "Qantas Loyalty Inclusion Rule"
   ClientHeight    =   7095
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   10425
   LinkTopic       =   "Form1"
   ScaleHeight     =   7095
   ScaleWidth      =   10425
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraRoomType 
      Caption         =   "Room Type"
      Height          =   4215
      Left            =   360
      TabIndex        =   9
      Top             =   1680
      Width           =   9735
      Begin VB.CommandButton cmdRoomType 
         Caption         =   "Delete"
         Height          =   315
         Index           =   1
         Left            =   8685
         TabIndex        =   12
         Top             =   240
         Width           =   885
      End
      Begin VB.CommandButton cmdRoomType 
         Caption         =   "Add"
         Height          =   315
         Index           =   0
         Left            =   7560
         TabIndex        =   11
         Top             =   240
         Width           =   885
      End
      Begin VB.ComboBox cmbRoomType 
         Height          =   315
         Left            =   120
         TabIndex        =   10
         Top             =   240
         Width           =   6630
      End
      Begin MSFlexGridLib.MSFlexGrid grdRoomType 
         Height          =   3360
         Left            =   120
         TabIndex        =   13
         Top             =   720
         Width           =   9480
         _ExtentX        =   16722
         _ExtentY        =   5927
         _Version        =   393216
         SelectionMode   =   1
      End
   End
   Begin VB.Frame fraPromotionExcl 
      Caption         =   "Promotion Exlcusion"
      Height          =   4215
      Left            =   360
      TabIndex        =   44
      Top             =   1680
      Width           =   9735
      Begin VB.ComboBox cmbPromotionExcl 
         Height          =   315
         Left            =   120
         TabIndex        =   47
         Top             =   240
         Width           =   6630
      End
      Begin VB.CommandButton cmdPromotionExcl 
         Caption         =   "Add"
         Height          =   315
         Index           =   0
         Left            =   7560
         TabIndex        =   46
         Top             =   240
         Width           =   885
      End
      Begin VB.CommandButton cmdPromotionExcl 
         Caption         =   "Delete"
         Height          =   315
         Index           =   1
         Left            =   8685
         TabIndex        =   45
         Top             =   240
         Width           =   885
      End
      Begin MSFlexGridLib.MSFlexGrid grdPromotionExcl 
         Height          =   3360
         Left            =   120
         TabIndex        =   48
         Top             =   720
         Width           =   9480
         _ExtentX        =   16722
         _ExtentY        =   5927
         _Version        =   393216
         SelectionMode   =   1
      End
   End
   Begin VB.Frame fraPromotion 
      Caption         =   "Promotion"
      Height          =   4215
      Left            =   360
      TabIndex        =   39
      Top             =   1680
      Width           =   9735
      Begin VB.ComboBox cmbPromotion 
         Height          =   315
         Left            =   120
         TabIndex        =   42
         Top             =   240
         Width           =   6630
      End
      Begin VB.CommandButton cmdPromotion 
         Caption         =   "Add"
         Height          =   315
         Index           =   0
         Left            =   7560
         TabIndex        =   41
         Top             =   240
         Width           =   885
      End
      Begin VB.CommandButton cmdPromotion 
         Caption         =   "Delete"
         Height          =   315
         Index           =   1
         Left            =   8685
         TabIndex        =   40
         Top             =   240
         Width           =   885
      End
      Begin MSFlexGridLib.MSFlexGrid grdPromotion 
         Height          =   3360
         Left            =   120
         TabIndex        =   43
         Top             =   720
         Width           =   9480
         _ExtentX        =   16722
         _ExtentY        =   5927
         _Version        =   393216
         SelectionMode   =   1
      End
   End
   Begin VB.Frame fraContractExcl 
      Caption         =   "Contract Exclusions"
      Height          =   4215
      Left            =   360
      TabIndex        =   34
      Top             =   1680
      Width           =   9735
      Begin VB.ComboBox cmbContractExcl 
         Height          =   315
         Left            =   120
         TabIndex        =   37
         Top             =   240
         Width           =   6630
      End
      Begin VB.CommandButton cmdContractExcl 
         Caption         =   "Add"
         Height          =   315
         Index           =   0
         Left            =   7560
         TabIndex        =   36
         Top             =   240
         Width           =   885
      End
      Begin VB.CommandButton cmdContractExcl 
         Caption         =   "Delete"
         Height          =   315
         Index           =   1
         Left            =   8685
         TabIndex        =   35
         Top             =   240
         Width           =   885
      End
      Begin MSFlexGridLib.MSFlexGrid grdContractExcl 
         Height          =   3360
         Left            =   120
         TabIndex        =   38
         Top             =   720
         Width           =   9480
         _ExtentX        =   16722
         _ExtentY        =   5927
         _Version        =   393216
         SelectionMode   =   1
      End
   End
   Begin VB.Frame fraContract 
      Caption         =   "Contract"
      Height          =   4215
      Left            =   360
      TabIndex        =   29
      Top             =   1680
      Width           =   9735
      Begin VB.ComboBox cmbContract 
         Height          =   315
         Left            =   120
         TabIndex        =   32
         Top             =   240
         Width           =   6630
      End
      Begin VB.CommandButton cmdContract 
         Caption         =   "Add"
         Height          =   315
         Index           =   0
         Left            =   7560
         TabIndex        =   31
         Top             =   240
         Width           =   885
      End
      Begin VB.CommandButton cmdContract 
         Caption         =   "Delete"
         Height          =   315
         Index           =   1
         Left            =   8685
         TabIndex        =   30
         Top             =   240
         Width           =   885
      End
      Begin MSFlexGridLib.MSFlexGrid grdContract 
         Height          =   3360
         Left            =   120
         TabIndex        =   33
         Top             =   720
         Width           =   9480
         _ExtentX        =   16722
         _ExtentY        =   5927
         _Version        =   393216
         SelectionMode   =   1
      End
   End
   Begin VB.Frame fraPackageExcl 
      Caption         =   "Package Exclusions"
      Height          =   4215
      Left            =   360
      TabIndex        =   24
      Top             =   1680
      Width           =   9735
      Begin VB.ComboBox cmbPackageExcl 
         Height          =   315
         Left            =   120
         TabIndex        =   27
         Top             =   240
         Width           =   6630
      End
      Begin VB.CommandButton cmdPackageExcl 
         Caption         =   "Add"
         Height          =   315
         Index           =   0
         Left            =   7560
         TabIndex        =   26
         Top             =   240
         Width           =   885
      End
      Begin VB.CommandButton cmdPackageExcl 
         Caption         =   "Delete"
         Height          =   315
         Index           =   1
         Left            =   8685
         TabIndex        =   25
         Top             =   240
         Width           =   885
      End
      Begin MSFlexGridLib.MSFlexGrid grdPackageExcl 
         Height          =   3360
         Left            =   120
         TabIndex        =   28
         Top             =   720
         Width           =   9480
         _ExtentX        =   16722
         _ExtentY        =   5927
         _Version        =   393216
         SelectionMode   =   1
      End
   End
   Begin VB.Frame fraPackage 
      Caption         =   "Package"
      Height          =   4215
      Left            =   360
      TabIndex        =   19
      Top             =   1680
      Width           =   9735
      Begin VB.ComboBox cmbPackage 
         Height          =   315
         Left            =   120
         TabIndex        =   22
         Top             =   240
         Width           =   6630
      End
      Begin VB.CommandButton cmdPackage 
         Caption         =   "Add"
         Height          =   315
         Index           =   0
         Left            =   7560
         TabIndex        =   21
         Top             =   240
         Width           =   885
      End
      Begin VB.CommandButton cmdPackage 
         Caption         =   "Delete"
         Height          =   315
         Index           =   1
         Left            =   8685
         TabIndex        =   20
         Top             =   240
         Width           =   885
      End
      Begin MSFlexGridLib.MSFlexGrid grdPackage 
         Height          =   3360
         Left            =   120
         TabIndex        =   23
         Top             =   720
         Width           =   9480
         _ExtentX        =   16722
         _ExtentY        =   5927
         _Version        =   393216
         SelectionMode   =   1
      End
   End
   Begin VB.Frame fraAllotment 
      Caption         =   "Allotment"
      Height          =   4215
      Left            =   360
      TabIndex        =   14
      Top             =   1680
      Width           =   9735
      Begin VB.ComboBox cmbAllotment 
         Height          =   315
         Left            =   120
         TabIndex        =   17
         Top             =   240
         Width           =   6630
      End
      Begin VB.CommandButton cmdAllotment 
         Caption         =   "Add"
         Height          =   315
         Index           =   0
         Left            =   7560
         TabIndex        =   16
         Top             =   240
         Width           =   885
      End
      Begin VB.CommandButton cmdAllotment 
         Caption         =   "Delete"
         Height          =   315
         Index           =   1
         Left            =   8685
         TabIndex        =   15
         Top             =   240
         Width           =   885
      End
      Begin MSFlexGridLib.MSFlexGrid grdAllotment 
         Height          =   3360
         Left            =   120
         TabIndex        =   18
         Top             =   720
         Width           =   9480
         _ExtentX        =   16722
         _ExtentY        =   5927
         _Version        =   393216
         SelectionMode   =   1
      End
   End
   Begin VB.TextBox txtDescription 
      Height          =   285
      Left            =   1680
      MaxLength       =   100
      TabIndex        =   1
      Top             =   240
      Width           =   8415
   End
   Begin VB.CheckBox chkIsActive 
      Height          =   255
      Left            =   9840
      TabIndex        =   3
      Top             =   720
      Width           =   255
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   495
      Left            =   9000
      TabIndex        =   6
      Top             =   6360
      Width           =   1215
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "Save"
      Height          =   495
      Left            =   7560
      TabIndex        =   5
      Top             =   6360
      Width           =   1215
   End
   Begin VB.ComboBox cmbSupplierType 
      Height          =   315
      Left            =   1680
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   720
      Width           =   3375
   End
   Begin MSComctlLib.TabStrip tabInvoice 
      Height          =   4935
      Left            =   105
      TabIndex        =   7
      Top             =   1200
      Width           =   10215
      _ExtentX        =   18018
      _ExtentY        =   8705
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   8
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Room Type"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Allotment Id"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Package"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab4 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Package (Excl)"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab5 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Contract"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab6 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Contract (Excl)"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab7 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Promotion"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab8 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Promotion (Excl)"
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin VB.Label Label10 
      Alignment       =   1  'Right Justify
      Caption         =   "Is Active?"
      Height          =   255
      Left            =   8235
      TabIndex        =   8
      Top             =   720
      Width           =   1485
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      Caption         =   "Contract Type"
      Height          =   375
      Left            =   75
      TabIndex        =   4
      Top             =   720
      Width           =   1485
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Description"
      Height          =   255
      Left            =   75
      TabIndex        =   0
      Top             =   240
      Width           =   1485
   End
End
Attribute VB_Name = "frmQantasLoyaltyItemInclusionModify"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' dc-mod APP-6402 2018-07-17 Qantas Points Maintenance Tables

Option Explicit

Dim Loading             As Boolean
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean
Dim gPreviousIndex      As Integer

Public SelectedID       As String
Public lFormHeight      As Long
Public lFormWidth       As Long

Private Type InitialData
    SupplierType As Integer
    RoomType As String
    AllotmentId As String
    Package As String
    PackageExcl As String
    Contract As String
    ContractExcl As String
    Promotion As String
    PromotionExcl As String
End Type
Dim OriginalData As InitialData

Private Sub cmdCancel_Click()

    Unload Me
    
End Sub

Private Sub cmbRoomType_KeyPress(KeyAscii As Integer)
Dim txtSQL$
    If KeyAscii = 13 Then
        If cmbRoomType.ListIndex >= 0 Then Exit Sub
        If Len(Trim$(cmbRoomType.Text)) <= 0 Then Exit Sub
        txtSQL$ = "SELECT id, '(' + convert(varchar(6), id) + ') ' + description FROM dbo.Lookup (nolock) Cross Apply udf_QFF_SupplierTypeDesc(" & cmbSupplierType.ItemData(cmbSupplierType.ListIndex) & ") s WHERE type = s.supplier_type_desc And description LIKE '" & Trim$(FixQuote(cmbRoomType.Text)) & "%' ORDER BY description"
        Call LoadBox_wText(cmbRoomType, txtSQL$, 1, vALL)
        cmdRoomType(0).enabled = True
    End If

End Sub

Private Sub cmbRoomType_LostFocus()
Dim txtSQL$

    If cmbRoomType.ListIndex >= 0 Then Exit Sub
    If Len(Trim$(cmbRoomType.Text)) <= 0 Then Exit Sub
txtSQL$ = "SELECT id, '(' + convert(varchar(6), id) + ') ' + description FROM dbo.Lookup (nolock) Cross Apply udf_QFF_SupplierTypeDesc(" & cmbSupplierType.ItemData(cmbSupplierType.ListIndex) & ") s WHERE type = s.supplier_type_desc And description LIKE '" & Trim$(FixQuote(cmbRoomType.Text)) & "%' ORDER BY description"
    Call LoadBox_wText(cmbRoomType, txtSQL$, 1, vALL)
    cmdRoomType(0).enabled = True
    
End Sub

Private Sub cmdRoomType_Click(Index As Integer)
Dim i As Integer

    Select Case Index
    Case 0:     'Add
        If cmbRoomType.ItemData(cmbRoomType.ListIndex) > 0 Then
            For i = 2 To grdRoomType.Rows - 1
                If grdRoomType.TextMatrix(i, 1) = cmbRoomType.ItemData(cmbRoomType.ListIndex) Then
                    Call MsgBox("RoomType is already selected in the list.", vbInformation, GetAppTitle)
                    Exit Sub
                End If
            Next i
            grdRoomType.AddItem ("" & vbTab & cmbRoomType.ItemData(cmbRoomType.ListIndex) & vbTab & Trim(Right(cmbRoomType.List(cmbRoomType.ListIndex), Len(cmbRoomType.List(cmbRoomType.ListIndex)) - InStr(cmbRoomType.List(cmbRoomType.ListIndex), ")"))) & vbTab & "")
        End If
    Case 1:     'Remove
        For i = Max(grdRoomType.row, grdRoomType.rowsel) To Min(grdRoomType.row, grdRoomType.rowsel) Step -1
            grdRoomType.row = i
            If grdRoomType.row > grdRoomType.FixedRows Then
                grdRoomType.RemoveItem (grdRoomType.row)
            End If
        Next i
    End Select
    cmbSupplierType.enabled = grdRoomType.Rows <= (grdRoomType.FixedRows + 1)
    
End Sub

Private Sub cmbAllotment_KeyPress(KeyAscii As Integer)
Dim txtSQL$

    If KeyAscii = 13 Then
        If cmbAllotment.ListIndex >= 0 Then Exit Sub
        If Len(Trim$(cmbAllotment.Text)) <= 0 Then Exit Sub
        txtSQL$ = "SELECT DISTINCT 0, allotment_id FROM dbo.inventory (nolock) WHERE inv_type LIKE 'A%' And release_action <> 'C' And allotment_id LIKE '" & Trim$(FixQuote(cmbAllotment.Text)) & "%' ORDER BY allotment_id"
        Call LoadBox_wText(cmbAllotment, txtSQL$, 1, vALL)
        cmdAllotment(0).enabled = True
    End If

End Sub

Private Sub cmbAllotment_LostFocus()
Dim txtSQL$

    If cmbAllotment.ListIndex >= 0 Then Exit Sub
    If Len(Trim$(cmbAllotment.Text)) <= 0 Then Exit Sub
    txtSQL$ = "SELECT DISTINCT 0, allotment_id FROM dbo.inventory (nolock) WHERE inv_type LIKE 'A%' And release_action <> 'C' And allotment_id LIKE '" & Trim$(FixQuote(cmbAllotment.Text)) & "%' ORDER BY allotment_id"
    Call LoadBox_wText(cmbAllotment, txtSQL$, 1, vALL)
    cmdAllotment(0).enabled = True
    
End Sub

Private Sub cmdAllotment_Click(Index As Integer)
Dim i As Integer

    Select Case Index
    Case 0:     'Add
        If cmbAllotment.ListIndex > 0 Then
            For i = 2 To grdAllotment.Rows - 1
                If grdAllotment.TextMatrix(i, 1) = cmbAllotment.List(cmbAllotment.ListIndex) Then
                    Call MsgBox("Allotment is already selected in the list.", vbInformation, GetAppTitle)
                    Exit Sub
                End If
            Next i
            grdAllotment.AddItem ("" & vbTab & cmbAllotment.List(cmbAllotment.ListIndex) & vbTab & "")
        End If
    Case 1:     'Remove
        For i = Max(grdAllotment.row, grdAllotment.rowsel) To Min(grdAllotment.row, grdAllotment.rowsel) Step -1
            grdAllotment.row = i
            If grdAllotment.row > grdAllotment.FixedRows Then
                grdAllotment.RemoveItem (grdAllotment.row)
            End If
        Next i
    End Select
    
End Sub

Private Sub cmbPackage_KeyPress(KeyAscii As Integer)
Dim txtSQL$

    If KeyAscii = 13 Then
        If cmbPackage.ListIndex >= 0 Then Exit Sub
        If Len(Trim$(cmbPackage.Text)) <= 0 Then Exit Sub
        txtSQL$ = "SELECT package_id, '(' + convert(varchar(6), package_id) + ') ' + pckg_description FROM dbo.package_header (nolock) WHERE pckg_description LIKE '" & Trim$(FixQuote(cmbPackage.Text)) & "%' AND status1 <> 'C' AND pckg_type <> 1 ORDER BY pckg_description"
        Call LoadBox_wText(cmbPackage, txtSQL$, 1, vALL)
        cmdPackage(0).enabled = True
    End If

End Sub

Private Sub cmbPackage_LostFocus()
Dim txtSQL$

    If cmbPackage.ListIndex >= 0 Then Exit Sub
    If Len(Trim$(cmbPackage.Text)) <= 0 Then Exit Sub
    txtSQL$ = "SELECT package_id, '(' + convert(varchar(6), package_id) + ') ' + pckg_description FROM dbo.package_header (nolock) WHERE pckg_description LIKE '" & Trim$(FixQuote(cmbPackage.Text)) & "%' AND status1 <> 'C' AND pckg_type <> 1 ORDER BY pckg_description"
    Call LoadBox_wText(cmbPackage, txtSQL$, 1, vALL)
    cmdPackage(0).enabled = True
    
End Sub

Private Sub cmdPackage_Click(Index As Integer)
Dim i As Integer

    Select Case Index
    Case 0:     'Add
        If cmbPackage.ItemData(cmbPackage.ListIndex) > 0 Then
            For i = 2 To grdPackage.Rows - 1
                If grdPackage.TextMatrix(i, 1) = cmbPackage.ItemData(cmbPackage.ListIndex) Then
                    Call MsgBox("Package is already selected in the list.", vbInformation, GetAppTitle)
                    Exit Sub
                End If
            Next i
            grdPackage.AddItem ("" & vbTab & cmbPackage.ItemData(cmbPackage.ListIndex) & vbTab & Trim(Right(cmbPackage.List(cmbPackage.ListIndex), Len(cmbPackage.List(cmbPackage.ListIndex)) - InStr(cmbPackage.List(cmbPackage.ListIndex), ")"))) & vbTab & "")
        End If
    Case 1:     'Remove
        For i = Max(grdPackage.row, grdPackage.rowsel) To Min(grdPackage.row, grdPackage.rowsel) Step -1
            grdPackage.row = i
            If grdPackage.row > grdPackage.FixedRows Then
                grdPackage.RemoveItem (grdPackage.row)
            End If
        Next i
    End Select
    
End Sub

Private Sub cmbPackageExcl_KeyPress(KeyAscii As Integer)
Dim txtSQL$

    If KeyAscii = 13 Then
        If cmbPackageExcl.ListIndex >= 0 Then Exit Sub
        If Len(Trim$(cmbPackageExcl.Text)) <= 0 Then Exit Sub
        txtSQL$ = "SELECT package_id, '(' + convert(varchar(6), package_id) + ') ' + pckg_description FROM dbo.package_header (nolock) WHERE pckg_description LIKE '" & Trim$(FixQuote(cmbPackageExcl.Text)) & "%' AND status1 <> 'C' AND pckg_type <> 1 ORDER BY pckg_description"
        Call LoadBox_wText(cmbPackageExcl, txtSQL$, 1, vALL)
        cmdPackageExcl(0).enabled = True
    End If

End Sub

Private Sub cmbPackageExcl_LostFocus()
Dim txtSQL$

    If cmbPackageExcl.ListIndex >= 0 Then Exit Sub
    If Len(Trim$(cmbPackageExcl.Text)) <= 0 Then Exit Sub
    txtSQL$ = "SELECT package_id, '(' + convert(varchar(6), package_id) + ') ' + pckg_description FROM dbo.package_header (nolock) WHERE pckg_description LIKE '" & Trim$(FixQuote(cmbPackageExcl.Text)) & "%' AND status1 <> 'C' AND pckg_type <> 1 ORDER BY pckg_description"
    Call LoadBox_wText(cmbPackageExcl, txtSQL$, 1, vALL)
    cmdPackageExcl(0).enabled = True
    
End Sub

Private Sub cmdPackageExcl_Click(Index As Integer)
Dim i As Integer

    Select Case Index
    Case 0:     'Add
        If cmbPackageExcl.ItemData(cmbPackageExcl.ListIndex) > 0 Then
            For i = 2 To grdPackageExcl.Rows - 1
                If grdPackageExcl.TextMatrix(i, 1) = cmbPackageExcl.ItemData(cmbPackageExcl.ListIndex) Then
                    Call MsgBox("Package Exclusion is already selected in the list.", vbInformation, GetAppTitle)
                    Exit Sub
                End If
            Next i
            grdPackageExcl.AddItem ("" & vbTab & cmbPackageExcl.ItemData(cmbPackageExcl.ListIndex) & vbTab & Trim(Right(cmbPackageExcl.List(cmbPackageExcl.ListIndex), Len(cmbPackageExcl.List(cmbPackageExcl.ListIndex)) - InStr(cmbPackageExcl.List(cmbPackageExcl.ListIndex), ")"))) & vbTab & "")
        End If
    Case 1:     'Remove
        For i = Max(grdPackageExcl.row, grdPackageExcl.rowsel) To Min(grdPackageExcl.row, grdPackageExcl.rowsel) Step -1
            grdPackageExcl.row = i
            If grdPackageExcl.row > grdPackageExcl.FixedRows Then
                grdPackageExcl.RemoveItem (grdPackageExcl.row)
            End If
        Next i
    End Select
    
End Sub

Private Sub cmbContract_KeyPress(KeyAscii As Integer)
Dim txtSQL$

    If KeyAscii = 13 Then
        If cmbContract.ListIndex >= 0 Then Exit Sub
        If Len(Trim$(cmbContract.Text)) <= 0 Then Exit Sub
        txtSQL$ = "SELECT contract_id, '(' + convert(varchar(6), contract_id) + ') ' + description FROM dbo.Contract (nolock) WHERE description LIKE '" & Trim$(FixQuote(cmbContract.Text)) & "%' AND status1 <> 'C' ORDER BY description"
        Call LoadBox_wText(cmbContract, txtSQL$, 1, vALL)
        cmdContract(0).enabled = True
    End If

End Sub

Private Sub cmbContract_LostFocus()
Dim txtSQL$

    If cmbContract.ListIndex >= 0 Then Exit Sub
    If Len(Trim$(cmbContract.Text)) <= 0 Then Exit Sub
    txtSQL$ = "SELECT contract_id, '(' + convert(varchar(6), contract_id) + ') ' + description FROM dbo.Contract (nolock) WHERE description LIKE '" & Trim$(FixQuote(cmbContract.Text)) & "%' AND status1 <> 'C' ORDER BY description"
    Call LoadBox_wText(cmbContract, txtSQL$, 1, vALL)
    cmdContract(0).enabled = True
    
End Sub

Private Sub cmdContract_Click(Index As Integer)
Dim i As Integer

    Select Case Index
    Case 0:     'Add
        If cmbContract.ItemData(cmbContract.ListIndex) > 0 Then
            For i = 2 To grdContract.Rows - 1
                If grdContract.TextMatrix(i, 1) = cmbContract.ItemData(cmbContract.ListIndex) Then
                    Call MsgBox("Contract is already selected in the list.", vbInformation, GetAppTitle)
                    Exit Sub
                End If
            Next i
            grdContract.AddItem ("" & vbTab & cmbContract.ItemData(cmbContract.ListIndex) & vbTab & Trim(Right(cmbContract.List(cmbContract.ListIndex), Len(cmbContract.List(cmbContract.ListIndex)) - InStr(cmbContract.List(cmbContract.ListIndex), ")"))) & vbTab & "")
        End If
    Case 1:     'Remove
        For i = Max(grdContract.row, grdContract.rowsel) To Min(grdContract.row, grdContract.rowsel) Step -1
            grdContract.row = i
            If grdContract.row > grdContract.FixedRows Then
                grdContract.RemoveItem (grdContract.row)
            End If
        Next i
    End Select
    
End Sub

Private Sub cmbContractExcl_KeyPress(KeyAscii As Integer)
Dim txtSQL$

    If KeyAscii = 13 Then
        If cmbContractExcl.ListIndex >= 0 Then Exit Sub
        If Len(Trim$(cmbContractExcl.Text)) <= 0 Then Exit Sub
        txtSQL$ = "SELECT contract_id, '(' + convert(varchar(6), contract_id) + ') ' + description FROM dbo.Contract (nolock) WHERE description LIKE '" & Trim$(FixQuote(cmbContractExcl.Text)) & "%' AND status1 <> 'C' ORDER BY description"
        Call LoadBox_wText(cmbContractExcl, txtSQL$, 1, vALL)
        cmdContractExcl(0).enabled = True
    End If

End Sub

Private Sub cmbContractExcl_LostFocus()
Dim txtSQL$

    If cmbContractExcl.ListIndex >= 0 Then Exit Sub
    If Len(Trim$(cmbContractExcl.Text)) <= 0 Then Exit Sub
    txtSQL$ = "SELECT contract_id, '(' + convert(varchar(6), contract_id) + ') ' + description FROM dbo.Contract (nolock) WHERE description LIKE '" & Trim$(FixQuote(cmbContractExcl.Text)) & "%' AND status1 <> 'C' ORDER BY description"
    Call LoadBox_wText(cmbContractExcl, txtSQL$, 1, vALL)
    cmdContractExcl(0).enabled = True
    
End Sub

Private Sub cmdContractExcl_Click(Index As Integer)
Dim i As Integer

    Select Case Index
    Case 0:     'Add
        If cmbContractExcl.ItemData(cmbContractExcl.ListIndex) > 0 Then
            For i = 2 To grdContractExcl.Rows - 1
                If grdContractExcl.TextMatrix(i, 1) = cmbContractExcl.ItemData(cmbContractExcl.ListIndex) Then
                    Call MsgBox("Contract Exclusion is already selected in the list.", vbInformation, GetAppTitle)
                    Exit Sub
                End If
            Next i
            grdContractExcl.AddItem ("" & vbTab & cmbContractExcl.ItemData(cmbContractExcl.ListIndex) & vbTab & Trim(Right(cmbContractExcl.List(cmbContractExcl.ListIndex), Len(cmbContractExcl.List(cmbContractExcl.ListIndex)) - InStr(cmbContractExcl.List(cmbContractExcl.ListIndex), ")"))) & vbTab & "")
        End If
    Case 1:     'Remove
        For i = Max(grdContractExcl.row, grdContractExcl.rowsel) To Min(grdContractExcl.row, grdContractExcl.rowsel) Step -1
            grdContractExcl.row = i
            If grdContractExcl.row > grdContractExcl.FixedRows Then
                grdContractExcl.RemoveItem (grdContractExcl.row)
            End If
        Next i
    End Select
    
End Sub

Private Sub cmbPromotion_KeyPress(KeyAscii As Integer)
Dim txtSQL$

    If KeyAscii = 13 Then
        If cmbPromotion.ListIndex >= 0 Then Exit Sub
        If Len(Trim$(cmbPromotion.Text)) <= 0 Then Exit Sub
        txtSQL$ = "SELECT promotion_number, '(' + convert(varchar(6), promotion_number) + ') ' + description FROM dbo.promotion (nolock) WHERE description LIKE '" & Trim$(FixQuote(cmbPromotion.Text)) & "%' ORDER BY description"
        Call LoadBox_wText(cmbPromotion, txtSQL$, 1, vALL)
        cmdPromotion(0).enabled = True
    End If

End Sub

Private Sub cmbPromotion_LostFocus()
Dim txtSQL$

    If cmbPromotion.ListIndex >= 0 Then Exit Sub
    If Len(Trim$(cmbPromotion.Text)) <= 0 Then Exit Sub
    txtSQL$ = "SELECT promotion_number, '(' + convert(varchar(6), promotion_number) + ') ' + description FROM dbo.promotion (nolock) WHERE description LIKE '" & Trim$(FixQuote(cmbPromotion.Text)) & "%' ORDER BY description"
    Call LoadBox_wText(cmbPromotion, txtSQL$, 1, vALL)
    cmdPromotion(0).enabled = True
    
End Sub

Private Sub cmdPromotion_Click(Index As Integer)
Dim i As Integer

    Select Case Index
    Case 0:     'Add
        If cmbPromotion.ItemData(cmbPromotion.ListIndex) > 0 Then
            For i = 2 To grdPromotion.Rows - 1
                If grdPromotion.TextMatrix(i, 1) = cmbPromotion.ItemData(cmbPromotion.ListIndex) Then
                    Call MsgBox("Promotion is already selected in the list.", vbInformation, GetAppTitle)
                    Exit Sub
                End If
            Next i
            grdPromotion.AddItem ("" & vbTab & cmbPromotion.ItemData(cmbPromotion.ListIndex) & vbTab & Trim(Right(cmbPromotion.List(cmbPromotion.ListIndex), Len(cmbPromotion.List(cmbPromotion.ListIndex)) - InStr(cmbPromotion.List(cmbPromotion.ListIndex), ")"))) & vbTab & "")
        End If
    Case 1:     'Remove
        For i = Max(grdPromotion.row, grdPromotion.rowsel) To Min(grdPromotion.row, grdPromotion.rowsel) Step -1
            grdPromotion.row = i
            If grdPromotion.row > grdPromotion.FixedRows Then
                grdPromotion.RemoveItem (grdPromotion.row)
            End If
        Next i
    End Select
    
End Sub

Private Sub cmbPromotionExcl_KeyPress(KeyAscii As Integer)
Dim txtSQL$

    If KeyAscii = 13 Then
        If cmbPromotionExcl.ListIndex >= 0 Then Exit Sub
        If Len(Trim$(cmbPromotionExcl.Text)) <= 0 Then Exit Sub
        txtSQL$ = "SELECT promotion_number, '(' + convert(varchar(6), promotion_number) + ') ' + description FROM dbo.promotion (nolock) WHERE description LIKE '" & Trim$(FixQuote(cmbPromotionExcl.Text)) & "%' ORDER BY description"
        Call LoadBox_wText(cmbPromotionExcl, txtSQL$, 1, vALL)
        cmdPromotionExcl(0).enabled = True
    End If

End Sub

Private Sub cmbPromotionExcl_LostFocus()
Dim txtSQL$

    If cmbPromotionExcl.ListIndex >= 0 Then Exit Sub
    If Len(Trim$(cmbPromotionExcl.Text)) <= 0 Then Exit Sub
    txtSQL$ = "SELECT promotion_number, '(' + convert(varchar(6), promotion_number) + ') ' + description FROM dbo.promotion (nolock) WHERE description LIKE '" & Trim$(FixQuote(cmbPromotionExcl.Text)) & "%' ORDER BY description"
    Call LoadBox_wText(cmbPromotionExcl, txtSQL$, 1, vALL)
    cmdPromotionExcl(0).enabled = True
    
End Sub

Private Sub cmdPromotionExcl_Click(Index As Integer)
Dim i As Integer

    Select Case Index
    Case 0:     'Add
        If cmbPromotionExcl.ItemData(cmbPromotionExcl.ListIndex) > 0 Then
            For i = 2 To grdPromotionExcl.Rows - 1
                If grdPromotionExcl.TextMatrix(i, 1) = cmbPromotionExcl.ItemData(cmbPromotionExcl.ListIndex) Then
                    Call MsgBox("Promotion Exclusion is already selected in the list.", vbInformation, GetAppTitle)
                    Exit Sub
                End If
            Next i
            grdPromotionExcl.AddItem ("" & vbTab & cmbPromotionExcl.ItemData(cmbPromotionExcl.ListIndex) & vbTab & Trim(Right(cmbPromotionExcl.List(cmbPromotionExcl.ListIndex), Len(cmbPromotionExcl.List(cmbPromotionExcl.ListIndex)) - InStr(cmbPromotionExcl.List(cmbPromotionExcl.ListIndex), ")"))) & vbTab & "")
        End If
    Case 1:     'Remove
        For i = Max(grdPromotionExcl.row, grdPromotionExcl.rowsel) To Min(grdPromotionExcl.row, grdPromotionExcl.rowsel) Step -1
            grdPromotionExcl.row = i
            If grdPromotionExcl.row > grdPromotionExcl.FixedRows Then
                grdPromotionExcl.RemoveItem (grdPromotionExcl.row)
            End If
        Next i
    End Select
    
End Sub

Private Sub cmdSave_Click()
Dim txtSQL$
Dim txtArray As String
Dim X
Dim iB      As Integer

    ' Validate user has valid selections
    If Len(Trim(txtDescription)) <= 0 Then
        iB = MsgBox("'Description' cannot be blank", vbCritical, GetAppTitle)
        txtDescription.SetFocus
        Exit Sub
    End If
    
    Call GetCommaCodesFromGrid(grdRoomType, OriginalData.RoomType)
    Call GetCommaCodesFromGrid(grdAllotment, OriginalData.AllotmentId)
    Call GetCommaCodesFromGrid(grdPackage, OriginalData.Package)
    
    If grdPackage.Rows > grdPackage.FixedRows + 1 Then
        OriginalData.PackageExcl = ""
    Else
        Call GetCommaCodesFromGrid(grdPackageExcl, OriginalData.PackageExcl)
        If OriginalData.PackageExcl = "0" Then OriginalData.PackageExcl = ""
    End If
    
    Call GetCommaCodesFromGrid(grdContract, OriginalData.Contract)
       
    If grdContract.Rows > grdContract.FixedRows + 1 Then
        OriginalData.ContractExcl = ""
    Else
        Call GetCommaCodesFromGrid(grdContractExcl, OriginalData.ContractExcl)
        If OriginalData.ContractExcl = "0" Then OriginalData.ContractExcl = ""
    End If
    
    Call GetCommaCodesFromGrid(grdPromotion, OriginalData.Promotion)
    
    If grdPromotion.Rows > grdPromotion.FixedRows + 1 Then
        OriginalData.PromotionExcl = ""
    Else
        Call GetCommaCodesFromGrid(grdPromotionExcl, OriginalData.PromotionExcl)
        If OriginalData.PromotionExcl = "0" Then OriginalData.PromotionExcl = ""
    End If
    
    If Trim(frmQantasLoyaltyItemInclusionModify.SelectedID) = "" Or Trim(frmQantasLoyaltyItemInclusionModify.SelectedID) = "0" Then
        ' New
        txtSQL$ = "Insert Into dbo.QFF_PointsItemInclusion (Description, SupplierTypeId, RoomTypeId, AllotmentId, PackageId, "
        txtSQL$ = txtSQL$ & "Excl_PackageId, ContractId, Excl_ContractId, PromotionId, Excl_PromotionId, IsActive) VALUES ( "
        txtSQL$ = txtSQL$ & "'" & FixQuote(Trim(txtDescription.Text)) & "', "
        txtSQL$ = txtSQL$ & cmbSupplierType.ItemData(cmbSupplierType.ListIndex) & ", "
        txtSQL$ = txtSQL$ & "'" & OriginalData.RoomType & "', "
        txtSQL$ = txtSQL$ & "'" & OriginalData.AllotmentId & "', "
        txtSQL$ = txtSQL$ & "'" & OriginalData.Package & "', "
        txtSQL$ = txtSQL$ & "'" & OriginalData.PackageExcl & "', "
        txtSQL$ = txtSQL$ & "'" & OriginalData.Contract & "', "
        txtSQL$ = txtSQL$ & "'" & OriginalData.ContractExcl & "', "
        txtSQL$ = txtSQL$ & "'" & OriginalData.Promotion & "', "
        txtSQL$ = txtSQL$ & "'" & OriginalData.PromotionExcl & "', "
        txtSQL$ = txtSQL$ & chkIsActive.Value & ")"
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            iB = MsgBox(" Unable to Save record - " & Err.Description, vbCritical, GetAppTitle)
        Else
            iB = MsgBox(" Your data has been successfully saved", vbInformation, GetAppTitle)
        End If
    Else
        ' Modify
        txtSQL$ = "Update dbo.QFF_PointsItemInclusion Set "
        txtSQL$ = txtSQL$ & "Description = '" & FixQuote(Trim(txtDescription.Text)) & "', "
        txtSQL$ = txtSQL$ & "SupplierTypeId = " & cmbSupplierType.ItemData(cmbSupplierType.ListIndex) & ", "
        txtSQL$ = txtSQL$ & "RoomTypeId = '" & OriginalData.RoomType & "', "
        txtSQL$ = txtSQL$ & "AllotmentId = '" & OriginalData.AllotmentId & "', "
        txtSQL$ = txtSQL$ & "PackageId = '" & OriginalData.Package & "', "
        txtSQL$ = txtSQL$ & "Excl_PackageId = '" & OriginalData.PackageExcl & "', "
        txtSQL$ = txtSQL$ & "ContractId = '" & OriginalData.Contract & "', "
        txtSQL$ = txtSQL$ & "Excl_ContractId = '" & OriginalData.ContractExcl & "', "
        txtSQL$ = txtSQL$ & "PromotionId = '" & OriginalData.Promotion & "', "
        txtSQL$ = txtSQL$ & "Excl_PromotionId = '" & OriginalData.PromotionExcl & "', "
        txtSQL$ = txtSQL$ & "IsActive = " & chkIsActive.Value
        txtSQL$ = txtSQL$ & " Where id = " & Trim(frmQantasLoyaltyItemInclusionModify.SelectedID)
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            iB = MsgBox(" Unable to Modify record - " & Err.Description, vbCritical, GetAppTitle)
        Else
            iB = MsgBox(" Your data has been successfully updated", vbInformation, GetAppTitle)
        End If
    End If
    
    gCHANGE = True
    Unload Me

End Sub

Private Sub Form_Activate()
On Error Resume Next

    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If

    PopulateForm
End Sub

Private Sub Form_Load()

    LoadForm
        
    Call InitForm(Me)
    
    Loading = True
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)

End Sub

Private Sub tabInvoice_BeforeClick(Cancel As Integer)

    gPreviousIndex = tabInvoice.SelectedItem.Index
    
End Sub

Private Sub tabInvoice_Click()

    If (grdPackage.Rows > (grdPackage.FixedRows + 1)) And (tabInvoice.SelectedItem.Index = 4) Then
        Call MsgBox("Package Exclusion filtering is not applicable when a specific Package has been selected.", vbOKOnly, GetAppTitle)
        tabInvoice.SelectedItem = tabInvoice.tabs(gPreviousIndex)
        Exit Sub
    End If

    If (grdContract.Rows > (grdContract.FixedRows + 1)) And (tabInvoice.SelectedItem.Index = 6) Then
        Call MsgBox("Contract Exclusion filtering is not applicable when a specific Contract has been selected.", vbOKOnly, GetAppTitle)
        tabInvoice.SelectedItem = tabInvoice.tabs(gPreviousIndex)
        Exit Sub
    End If
    
    If (grdPromotion.Rows > (grdPromotion.FixedRows + 1)) And (tabInvoice.SelectedItem.Index = 8) Then
        Call MsgBox("Promotion Exclusion filtering is not applicable when a specific Promotion has been selected.", vbOKOnly, GetAppTitle)
        tabInvoice.SelectedItem = tabInvoice.tabs(gPreviousIndex)
        Exit Sub
    End If
    
    Select Case tabInvoice.SelectedItem.Index
        Case 1:
            fraRoomType.ZOrder 0
        Case 2:
            fraAllotment.ZOrder 0
        Case 3:
            fraPackage.ZOrder 0
        Case 4:
            fraPackageExcl.ZOrder 0
        Case 5:
            fraContract.ZOrder 0
        Case 6:
            fraContractExcl.ZOrder 0
        Case 7:
            fraPromotion.ZOrder 0
        Case 8:
            fraPromotionExcl.ZOrder 0
    End Select

End Sub

' ##################################################################################################################

Private Sub GetCommaCodesFromGrid(ByRef Control As Object, ByRef OutPutArray As String)
Dim X   As Integer

    ' Create a string containing the ID's (stored in the Lookup table) for items the user has selected from different list boxes eg 2,5,100,234
    OutPutArray = ""
    If Control.Rows < 3 Then
        OutPutArray = "0,"
    Else
        For X = 2 To Control.Rows - 1
            If Trim(Control.TextMatrix(X, 1)) <> "" Then OutPutArray = OutPutArray & Trim(Control.TextMatrix(X, 1)) & ","
        Next X
    End If
    If Len(OutPutArray) > 0 Then OutPutArray = mId(OutPutArray, 1, Len(OutPutArray) - 1)
      
End Sub

Private Sub LoadForm()
Dim txtSQL$

    Loading = True
    
    txtSQL$ = "Select Id, convert(varchar(6), Id) + ' - ' + description From Lookup Where Type = 'CONTRACT TYPE' And Id > 0 Order By Id"
    Call LoadBox_wText(cmbSupplierType, txtSQL$, 0, "[None]")
    
    grdRoomType.Cols = 3
    grdRoomType.Rows = 2
    grdRoomType.ColWidth(0) = 0
    grdRoomType.ColWidth(1) = 1000
    grdRoomType.ColWidth(2) = 7500
    grdRoomType.RowHeight(1) = 0    'Always need one non fixed row in grid
    Call CLEARGrid(grdRoomType, "ID" & vbTab & "Room Type")
    
    grdAllotment.Cols = 2
    grdAllotment.Rows = 2
    grdAllotment.ColWidth(0) = 0
    grdAllotment.ColWidth(1) = 3750
    grdAllotment.RowHeight(1) = 0    'Always need one non fixed row in grid
    Call CLEARGrid(grdAllotment, "Allotment Id")
            
    grdPackage.Cols = 3
    grdPackage.Rows = 2
    grdPackage.ColWidth(0) = 0
    grdPackage.ColWidth(1) = 1000
    grdPackage.ColWidth(2) = 7500
    grdPackage.RowHeight(1) = 0    'Always need one non fixed row in grid
    Call CLEARGrid(grdPackage, "ID" & vbTab & "Package Name")
    
    grdPackageExcl.Cols = 3
    grdPackageExcl.Rows = 2
    grdPackageExcl.ColWidth(0) = 0
    grdPackageExcl.ColWidth(1) = 1000
    grdPackageExcl.ColWidth(2) = 7500
    grdPackageExcl.RowHeight(1) = 0    'Always need one non fixed row in grid
    Call CLEARGrid(grdPackageExcl, "ID" & vbTab & "Package Name")
    
    grdContract.Cols = 3
    grdContract.Rows = 2
    grdContract.ColWidth(0) = 0
    grdContract.ColWidth(1) = 1000
    grdContract.ColWidth(2) = 7500
    grdContract.RowHeight(1) = 0    'Always need one non fixed row in grid
    Call CLEARGrid(grdContract, "ID" & vbTab & "Contract Name")
    
    grdContractExcl.Cols = 3
    grdContractExcl.Rows = 2
    grdContractExcl.ColWidth(0) = 0
    grdContractExcl.ColWidth(1) = 1000
    grdContractExcl.ColWidth(2) = 7500
    grdContractExcl.RowHeight(1) = 0    'Always need one non fixed row in grid
    Call CLEARGrid(grdContractExcl, "ID" & vbTab & "Contract Name")
    
    grdPromotion.Cols = 3
    grdPromotion.Rows = 2
    grdPromotion.ColWidth(0) = 0
    grdPromotion.ColWidth(1) = 1000
    grdPromotion.ColWidth(2) = 7500
    grdPromotion.RowHeight(1) = 0    'Always need one non fixed row in grid
    Call CLEARGrid(grdPromotion, "ID" & vbTab & "Promotion Name")
    
    grdPromotionExcl.Cols = 3
    grdPromotionExcl.Rows = 2
    grdPromotionExcl.ColWidth(0) = 0
    grdPromotionExcl.ColWidth(1) = 1000
    grdPromotionExcl.ColWidth(2) = 7500
    grdPromotionExcl.RowHeight(1) = 0    'Always need one non fixed row in grid
    Call CLEARGrid(grdPromotionExcl, "ID" & vbTab & "Promotion Name")
    
    cmdRoomType(0).enabled = False
    cmdAllotment(0).enabled = False
    cmdPackage(0).enabled = False
    cmdPackageExcl(0).enabled = False
    cmdContract(0).enabled = False
    cmdContractExcl(0).enabled = False
    cmdPromotion(0).enabled = False
    cmdPromotionExcl(0).enabled = False
    
End Sub

Private Sub PopulateForm()
Dim txtSQL$
Dim X As Integer
Dim Y As Integer
Dim StringArray() As String

    If Trim(frmQantasLoyaltyItemInclusionModify.SelectedID) <> "0" Then ' Modify or Delete
        txtSQL$ = "SELECT  * FROM dbo.QFF_PointsItemInclusion where ID = " & Trim(frmQantasLoyaltyItemInclusionModify.SelectedID)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            RECSET(0).MoveFirst
            
            ' Save the original settings
            With OriginalData
                .SupplierType = RECSET(0)("SupplierTypeId")
                .RoomType = Trim(RECSET(0)("RoomTypeId"))
                .AllotmentId = Trim(RECSET(0)("AllotmentId"))
                .Package = Trim(RECSET(0)("PackageId"))
                .PackageExcl = Trim(RECSET(0)("Excl_PackageId"))
                .Contract = Trim(RECSET(0)("ContractId"))
                .ContractExcl = Trim(RECSET(0)("Excl_ContractId"))
                .Promotion = Trim(RECSET(0)("PromotionId"))
                .PromotionExcl = Trim(RECSET(0)("Excl_PromotionId"))
            End With
            
            txtDescription = Trim(RECSET(0)("Description"))
            Call ChooseItem(cmbSupplierType, OriginalData.SupplierType)
            
            ' Set Room Type
            If InStr(OriginalData.RoomType, ",") > 0 Then
                StringArray = Split(OriginalData.RoomType, ",")
            Else
                ReDim StringArray(0)
                StringArray(0) = OriginalData.RoomType
            End If
            For X = LBound(StringArray) To UBound(StringArray)
                If Val(StringArray(X)) > 0 Then
                    grdRoomType.AddItem ("" & vbTab & Val(StringArray(X)) & vbTab & "" & vbTab & "")
                    txtSQL$ = "SELECT description from dbo.lookup (nolock) Cross Apply udf_QFF_SupplierTypeDesc( " & OriginalData.SupplierType & ") s WHERE type = s.supplier_type_desc and id=" & Val(StringArray(X))
                    If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                        grdRoomType.TextMatrix(grdRoomType.Rows - 1, 2) = RECSET(1)("description")
                    End If
                End If
            Next X
            ' Set Allotment Id
            If InStr(OriginalData.AllotmentId, ",") > 0 Then
                StringArray = Split(OriginalData.AllotmentId, ",")
            Else
                ReDim StringArray(0)
                StringArray(0) = OriginalData.AllotmentId
            End If
            For X = LBound(StringArray) To UBound(StringArray)
                If Len(StringArray(X)) > 0 And StringArray(X) <> "0" Then
                    grdAllotment.AddItem ("" & vbTab & StringArray(X) & vbTab & "")
                End If
            Next X
            ' Set Package
            If InStr(RECSET(0)("PackageId"), ",") > 0 Then
                StringArray = Split(RECSET(0)("PackageId"), ",")
            Else
                ReDim StringArray(0)
                StringArray(0) = RECSET(0)("PackageId")
            End If
            For X = LBound(StringArray) To UBound(StringArray)
                If Val(StringArray(X)) > 0 Then
                    grdPackage.AddItem ("" & vbTab & Val(StringArray(X)) & vbTab & "" & vbTab & "")
                    txtSQL$ = "SELECT pckg_description FROM dbo.package_header (nolock) WHERE package_id = " & Val(StringArray(X))
                    If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                        grdPackage.TextMatrix(grdPackage.Rows - 1, 2) = RECSET(1)("pckg_description")
                    End If
                End If
            Next X
            ' Set Package Exclusion
            If InStr(RECSET(0)("Excl_PackageId"), ",") > 0 Then
                StringArray = Split(RECSET(0)("Excl_PackageId"), ",")
            Else
                ReDim StringArray(0)
                StringArray(0) = RECSET(0)("Excl_PackageId")
            End If
            For X = LBound(StringArray) To UBound(StringArray)
                If Val(StringArray(X)) > 0 Then
                    grdPackageExcl.AddItem ("" & vbTab & Val(StringArray(X)) & vbTab & "" & vbTab & "")
                    txtSQL$ = "SELECT pckg_description FROM dbo.package_header (nolock) WHERE package_id = " & Val(StringArray(X))
                    If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                        grdPackageExcl.TextMatrix(grdPackageExcl.Rows - 1, 2) = RECSET(1)("pckg_description")
                    End If
                End If
            Next X
            ' Set Contract
            If InStr(RECSET(0)("ContractId"), ",") > 0 Then
                StringArray = Split(RECSET(0)("ContractId"), ",")
            Else
                ReDim StringArray(0)
                StringArray(0) = RECSET(0)("ContractId")
            End If
            For X = LBound(StringArray) To UBound(StringArray)
                If Val(StringArray(X)) > 0 Then
                    grdContract.AddItem ("" & vbTab & Val(StringArray(X)) & vbTab & "" & vbTab & "")
                    txtSQL$ = "SELECT description FROM dbo.contract (nolock) WHERE contract_id = " & Val(StringArray(X))
                    If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                        grdContract.TextMatrix(grdContract.Rows - 1, 2) = RECSET(1)("description")
                    End If
                End If
            Next X
            ' Set Contract Exclusions
            If InStr(RECSET(0)("Excl_ContractId"), ",") > 0 Then
                StringArray = Split(RECSET(0)("Excl_ContractId"), ",")
            Else
                ReDim StringArray(0)
                StringArray(0) = RECSET(0)("Excl_ContractId")
            End If
            For X = LBound(StringArray) To UBound(StringArray)
                If Val(StringArray(X)) > 0 Then
                    grdContractExcl.AddItem ("" & vbTab & Val(StringArray(X)) & vbTab & "" & vbTab & "")
                    txtSQL$ = "SELECT description FROM dbo.contract (nolock) WHERE contract_id = " & Val(StringArray(X))
                    If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                        grdContractExcl.TextMatrix(grdContractExcl.Rows - 1, 2) = RECSET(1)("description")
                    End If
                End If
            Next X
            ' Set Promotion
            If InStr(RECSET(0)("PromotionId"), ",") > 0 Then
                StringArray = Split(RECSET(0)("PromotionId"), ",")
            Else
                ReDim StringArray(0)
                StringArray(0) = RECSET(0)("PromotionId")
            End If
            For X = LBound(StringArray) To UBound(StringArray)
                If Val(StringArray(X)) > 0 Then
                    grdPromotion.AddItem ("" & vbTab & Val(StringArray(X)) & vbTab & "" & vbTab & "")
                    txtSQL$ = "SELECT description FROM dbo.promotion (nolock) WHERE promotion_number = " & Val(StringArray(X))
                    If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                        grdPromotion.TextMatrix(grdPromotion.Rows - 1, 2) = RECSET(1)("description")
                    End If
                End If
            Next X
            ' Set Promotion Exlcusion
            If InStr(RECSET(0)("Excl_PromotionId"), ",") > 0 Then
                StringArray = Split(RECSET(0)("Excl_PromotionId"), ",")
            Else
                ReDim StringArray(0)
                StringArray(0) = RECSET(0)("Excl_PromotionId")
            End If
            For X = LBound(StringArray) To UBound(StringArray)
                If Val(StringArray(X)) > 0 Then
                    grdPromotionExcl.AddItem ("" & vbTab & Val(StringArray(X)) & vbTab & "" & vbTab & "")
                    txtSQL$ = "SELECT description FROM dbo.promotion (nolock) WHERE promotion_number = " & Val(StringArray(X))
                    If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                        grdPromotionExcl.TextMatrix(grdPromotionExcl.Rows - 1, 2) = RECSET(1)("description")
                    End If
                End If
            Next X
            
            chkIsActive.Value = IIf(RECSET(0)("IsActive") = True, 1, 0)
        End If
        
        If gSecureCode <> "ISYS" Then
            cmdRoomType(1).enabled = False
            cmdAllotment(1).enabled = False
            cmdPackage(1).enabled = False
            cmdPackageExcl(1).enabled = False
            cmdContract(1).enabled = False
            cmdContractExcl(1).enabled = False
            cmdPromotion(1).enabled = False
            cmdPromotionExcl(1).enabled = False
            If chkIsActive = False Then
                txtDescription.enabled = False
                cmbSupplierType.enabled = False
                chkIsActive.enabled = False
                fraRoomType.enabled = False
                fraAllotment.enabled = False
                fraPackage.enabled = False
                fraPackageExcl.enabled = False
                fraContract.enabled = False
                fraContractExcl.enabled = False
                fraPromotion.enabled = False
                fraPromotionExcl.enabled = False
                prvModify = False
            End If
        End If
        
        cmbSupplierType.enabled = grdRoomType.Rows <= (grdRoomType.FixedRows + 1)
    Else
        ' New
        With OriginalData
            .RoomType = ""
            .AllotmentId = ""
            .Package = ""
            .PackageExcl = ""
            .Contract = ""
            .ContractExcl = ""
            .Promotion = ""
            .PromotionExcl = ""
        End With
        
        cmbSupplierType.ListIndex = 0
        chkIsActive = 1
    End If
    
    cmdSave.enabled = prvModify
    Loading = False
    
End Sub
