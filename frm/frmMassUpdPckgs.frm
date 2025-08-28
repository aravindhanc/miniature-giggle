VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmMassUpdPckgs 
   Caption         =   "Mass Update Packages"
   ClientHeight    =   9600
   ClientLeft      =   255
   ClientTop       =   540
   ClientWidth     =   11880
   LinkTopic       =   "Form1"
   ScaleHeight     =   9600
   ScaleWidth      =   11880
   Begin VB.Frame fra 
      Caption         =   "Package Status"
      Height          =   615
      Index           =   1
      Left            =   3600
      TabIndex        =   14
      Top             =   720
      Width           =   5295
      Begin VB.CheckBox chkStat 
         Caption         =   "Loading"
         Height          =   255
         Index           =   0
         Left            =   2760
         TabIndex        =   5
         Tag             =   "L"
         Top             =   240
         Value           =   1  'Checked
         Width           =   1215
      End
      Begin VB.CheckBox chkStat 
         Caption         =   "Closed"
         Height          =   255
         Index           =   3
         Left            =   4080
         TabIndex        =   6
         Tag             =   "C"
         Top             =   240
         Width           =   1095
      End
      Begin VB.CheckBox chkStat 
         Caption         =   "Pending"
         Height          =   255
         Index           =   2
         Left            =   1440
         TabIndex        =   4
         Tag             =   "P"
         Top             =   240
         Value           =   1  'Checked
         Width           =   1095
      End
      Begin VB.CheckBox chkStat 
         Caption         =   "On Sale"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   3
         Tag             =   "S"
         Top             =   240
         Value           =   1  'Checked
         Width           =   1095
      End
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Exit"
      Height          =   375
      Index           =   2
      Left            =   10200
      TabIndex        =   11
      Top             =   9120
      Width           =   1335
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Find Packages"
      Height          =   495
      Index           =   0
      Left            =   10320
      TabIndex        =   7
      Top             =   840
      Width           =   1455
   End
   Begin VB.Frame fme 
      Height          =   7575
      Index           =   1
      Left            =   0
      TabIndex        =   12
      Top             =   1440
      Width           =   11775
      Begin VB.CheckBox chk 
         Caption         =   "Select &All"
         Height          =   255
         Left            =   120
         TabIndex        =   9
         Top             =   7080
         Width           =   1095
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "Update Packages"
         Height          =   375
         Index           =   1
         Left            =   9840
         TabIndex        =   10
         Top             =   7080
         Width           =   1695
      End
      Begin MSFlexGridLib.MSFlexGrid grd 
         Height          =   6615
         Left            =   120
         TabIndex        =   8
         Top             =   360
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   11668
         _Version        =   393216
         Cols            =   8
         SelectionMode   =   1
         AllowUserResizing=   1
      End
      Begin VB.Label lblW 
         Caption         =   "Please click the 'X' column to select a booking for receivables."
         ForeColor       =   &H80000002&
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   13
         Top             =   165
         Width           =   4575
      End
   End
   Begin VB.Frame fme 
      Caption         =   "Modification Type :"
      Height          =   975
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   360
      Width           =   3135
      Begin VB.OptionButton optType 
         Caption         =   "Contract Name Change"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   2
         Top             =   600
         Width           =   2655
      End
      Begin VB.OptionButton optType 
         Caption         =   "Supplier Change"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   1
         Top             =   240
         Value           =   -1  'True
         Width           =   1695
      End
   End
End
Attribute VB_Name = "frmMassUpdPckgs"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Integer
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub btnsel_Click(Index As Integer)
Dim txtSQL As String
Dim supp As Integer
Dim i As Integer
Dim checked As Boolean
Dim pckgstatus As String
    
    'Validate reservation status
    checked = False
    For i = 0 To 3
        If chkStat(i).Value = vbChecked Then
            checked = True
            Exit For
        End If
    Next i
    If checked = False Then
        Call MsgBox("Select a package status.", vbExclamation, GetAppTitle)
        Exit Sub
    End If

    pckgstatus = ""
    For i = 0 To 3
        If chkStat(i).Value = vbChecked Then
            If pckgstatus = "" Then
                pckgstatus = "'" & chkStat(i).Tag & "'"
            Else
                pckgstatus = pckgstatus & ", '" & chkStat(i).Tag & "'"
            End If
        End If
    Next i

    If Index = 0 Then
        If optType(0).Value = True Or optType(1).Value = True Then
            txtSQL = "select distinct package_header_view.package_id as pckgnum, " & _
                    "'', package_header_view.package_id, " & _
                    "package_header_view.pckg_description, " & _
                    "package_header_view.status, " & _
                    "package_header_view.creator_id, " & _
                    "package_header_view.no_days, " & _
                    "package_header_view.brand_description, " & _
                    "package_header_view.type_description, " & _
                    "package_header_view.market_description, " & _
                    "package_header_view.classification_description, " & _
                    "'(' + rtrim(convert(varchar(10), package_detail_supplier.supplier_id)) + ')' + rtrim(supplier.Name) as supplier_name " & _
                    "From dbo.package_header_view " & _
                    "inner join dbo.package_detail_supplier on package_header_view.package_id = package_detail_supplier.package_id " & _
                    "inner join dbo.supplier on supplier.supplier_id = package_detail_supplier.supplier_id " & _
                    "Where package_detail_supplier.contract_id = " & CLng(Me.Tag) & " And package_detail_supplier.supplier_id > 0 " & _
                    " And package_header_view.status1 IN (" & pckgstatus & ")" & _
                    "order by package_header_view.status, package_header_view.pckg_description"
                        
            'Set grid column widths
            grd.Cols = 12
            grd.ColWidth(0) = 0
            grd.ColWidth(1) = 180   'x
            grd.ColWidth(2) = 600   'Package#
            grd.ColAlignment(2) = flexAlignLeftCenter
            grd.ColWidth(3) = 2500  'Pckg_Description
            grd.ColAlignment(3) = flexAlignLeftCenter
            grd.ColWidth(4) = 800   'Status
            grd.ColAlignment(4) = flexAlignLeftCenter
            grd.ColWidth(5) = 900  'Creator
            grd.ColWidth(6) = 550  '#Days
            grd.ColWidth(7) = 1000  'Brand
            grd.ColAlignment(7) = flexAlignLeftCenter
            grd.ColWidth(8) = 1000   'Package Type
            grd.ColAlignment(8) = flexAlignLeftCenter
            grd.ColWidth(9) = 1000     'Tour Market
            grd.ColAlignment(9) = flexAlignLeftCenter
            grd.ColWidth(10) = 1000  'Tour Class
            grd.ColAlignment(10) = flexAlignLeftCenter
            grd.ColWidth(11) = 1500    'Supplier#
            grd.ColAlignment(11) = flexAlignLeftCenter
        
            'Clear and LoadVBForm the grid
            Call CLEARGrid(grd, "x" & vbTab & "Pckg#" & vbTab & "Name" & vbTab & "Status" & vbTab & "Creator" & vbTab & "#Days" & vbTab & "Brand" & vbTab & "Pckg Type" & vbTab & "Tour Market" & vbTab & "Tour Class" & vbTab & "Current Supplier")
            Call LoadGrid(grd, txtSQL, "x" & vbTab & "Pckg#" & vbTab & "Name" & vbTab & "Status" & vbTab & "Creator" & vbTab & "#Days" & vbTab & "Brand" & vbTab & "Pckg Type" & vbTab & "Tour Market" & vbTab & "Tour Class" & vbTab & "Current Supplier")
        End If
    ElseIf Index = 1 Then
        'update packages
        'Loop through selected grid rows
        If optType(0).Value = True Or optType(1).Value = True Then
            
            If MsgBox("Are you sure you want to Update the selected packages?", vbYesNo, "Confirm") = vbNo Then Exit Sub
            
            If optType(0).Value = True Then
                'Retrieve the current supplier# for this contract
                txtSQL = "SELECT DISTINCT supplier_id FROM contract_detail WHERE contract_id = " & Me.Tag
                If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
                    If Not RECSET(0).EOF Then
                        supp = RECSET(0)("supplier_id")
                    Else
                        MsgBox "There is a problem with this contract. If problem persists contact HelpDesk.", vbExclamation, GetAppTitle
                        Exit Sub
                    End If
                Else
                    MsgBox "There is a problem with this contract. If problem persists contact HelpDesk.", vbExclamation, GetAppTitle
                    Exit Sub
                End If
                    
                txtSQL = ""
                For i = 1 To grd.Rows - 1
                    If grd.TextMatrix(i, 1) = "x" Then
                        If Trim(txtSQL) = "" Then
                            txtSQL = "update dbo.package_detail_supplier " & _
                                        " set supplier_id = " & supp & _
                                        " where package_id = " & grd.TextMatrix(i, 2) & _
                                        " and contract_id = " & Me.Tag & _
                                        " and supplier_id > 0"
                        Else
                            txtSQL = txtSQL & "; update dbo.package_detail_supplier " & _
                                        " set supplier_id = " & supp & _
                                        " where package_id = " & grd.TextMatrix(i, 2) & _
                                        " and contract_id = " & Me.Tag & _
                                        " and supplier_id > 0"
                        End If
                        txtSQL = txtSQL & "; exec dbo.usp_update_pckg_layout_desc " & grd.TextMatrix(i, 2)
                    End If
                Next i
            Else
                txtSQL = ""
                For i = 1 To grd.Rows - 1
                    If grd.TextMatrix(i, 1) = "x" Then
                        If Trim(txtSQL) = "" Then
                            txtSQL = "exec dbo.usp_update_pckg_layout_desc " & grd.TextMatrix(i, 2)
                        Else
                            txtSQL = txtSQL & "; exec dbo.usp_update_pckg_layout_desc " & grd.TextMatrix(i, 2)
                        End If
                    End If
                Next i
            End If
            
            gDB.BeginTrans
            If ATTEMPT(0, STOREDPROC, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                MsgBox "Packages have NOT been updated! Please try again.", vbExclamation, GetAppTitle
                Exit Sub
            End If
            gDB.CommitTrans
            MsgBox "Packages have been updated!", vbExclamation, GetAppTitle
        Else
            MsgBox "No items in the list have been selected.", vbExclamation, GetAppTitle
        End If
    ElseIf Index = 2 Then
        Unload Me
    End If
    
End Sub

Private Sub chk_Click()
    Dim i As Integer
    
    If chk.Value = 1 Then
        'Select all rows
        For i = 1 To grd.Rows - 1
            grd.TextArray(i * grd.Cols + 1) = "x"
        Next i
    Else
        'Deselect all rows
        For i = 1 To grd.Rows - 1
            grd.TextArray(i * grd.Cols + 1) = ""
        Next i
    End If

End Sub

Private Sub Form_Load()

    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub grd_Click()
    
    'Select/Deselect row
    If grd.TextArray(grd.row * grd.Cols + 1) = "" Then
        grd.Text = "x"
    Else
        grd.Text = ""
    End If

End Sub

