VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmPromotion 
   Caption         =   "Promotions & Special Fares"
   ClientHeight    =   8790
   ClientLeft      =   75
   ClientTop       =   675
   ClientWidth     =   12990
   Icon            =   "frmPromotion.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   8790
   ScaleWidth      =   12990
   Begin VB.CommandButton cmdExit 
      Caption         =   "Close"
      Height          =   375
      Left            =   11880
      TabIndex        =   11
      Top             =   240
      Width           =   1095
   End
   Begin MSFlexGridLib.MSFlexGrid grdPromotion 
      Height          =   5055
      Left            =   120
      TabIndex        =   12
      Top             =   3720
      Width           =   12675
      _ExtentX        =   22357
      _ExtentY        =   8916
      _Version        =   393216
      SelectionMode   =   1
      AllowUserResizing=   1
   End
   Begin VB.Frame Frame1 
      Caption         =   "Search Criteria :"
      Height          =   3495
      Index           =   1
      Left            =   120
      TabIndex        =   13
      Top             =   120
      Width           =   11655
      Begin VB.ComboBox cmbPackage 
         Height          =   315
         Left            =   2520
         TabIndex        =   9
         Text            =   "cmbPackage"
         Top             =   3000
         Width           =   7935
      End
      Begin VB.CommandButton cmdCust 
         Caption         =   "..."
         Height          =   255
         Left            =   9240
         TabIndex        =   8
         Top             =   2640
         Width           =   435
      End
      Begin VB.TextBox txtPromoNo 
         Height          =   285
         Left            =   2520
         MaxLength       =   6
         TabIndex        =   6
         Top             =   2280
         Width           =   2055
      End
      Begin VB.ComboBox cmbPromoStatus 
         Height          =   315
         Left            =   2520
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   1920
         Width           =   3615
      End
      Begin VB.ComboBox cmbCustMarket 
         Height          =   315
         Left            =   2520
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   1590
         Width           =   3615
      End
      Begin VB.TextBox txtPromoDesc 
         Height          =   285
         Left            =   2520
         TabIndex        =   3
         Top             =   1270
         Width           =   5175
      End
      Begin VB.TextBox txtPromoCode 
         Height          =   285
         Left            =   2520
         TabIndex        =   2
         Top             =   960
         Width           =   3615
      End
      Begin VB.ComboBox cmbPromoType 
         Height          =   315
         Left            =   2520
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   600
         Width           =   3615
      End
      Begin VB.ComboBox cmbCompany 
         Height          =   315
         Left            =   2520
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   240
         Width           =   3615
      End
      Begin VB.CommandButton cmdFind 
         Caption         =   "Find"
         Height          =   375
         Left            =   10560
         TabIndex        =   10
         Top             =   3000
         Width           =   975
      End
      Begin VB.Label Label5 
         Caption         =   "NOTE : Searching by Customer Market, Customer && Package will only show promotions specific to these"
         Height          =   735
         Left            =   8760
         TabIndex        =   23
         Top             =   1800
         Width           =   2775
      End
      Begin VB.Label Label2 
         Caption         =   "Package :"
         Height          =   255
         Index           =   4
         Left            =   240
         TabIndex        =   22
         Top             =   3030
         Width           =   1335
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Customer:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   6
         Left            =   240
         TabIndex        =   21
         Top             =   2655
         Width           =   735
      End
      Begin VB.Label lblCust 
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000001&
         Height          =   285
         Left            =   2520
         TabIndex        =   7
         Top             =   2640
         Width           =   6615
      End
      Begin VB.Label Label2 
         Caption         =   "Promotion# :"
         Height          =   255
         Index           =   3
         Left            =   240
         TabIndex        =   20
         Top             =   2280
         Width           =   975
      End
      Begin VB.Label Label2 
         Caption         =   "Status :"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   19
         Top             =   1950
         Width           =   615
      End
      Begin VB.Label Label2 
         Caption         =   "Customer Market :"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   18
         Top             =   1650
         Width           =   1335
      End
      Begin VB.Label Label4 
         Caption         =   "Promotion Description Like :"
         Height          =   255
         Left            =   240
         TabIndex        =   17
         Top             =   1350
         Width           =   2055
      End
      Begin VB.Label Label3 
         Caption         =   "Promotion Code Like :"
         Height          =   255
         Left            =   240
         TabIndex        =   16
         Top             =   990
         Width           =   1575
      End
      Begin VB.Label Label2 
         Caption         =   "Promotion Type :"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   15
         Top             =   660
         Width           =   1335
      End
      Begin VB.Label Label1 
         Caption         =   "Company :"
         Height          =   255
         Left            =   240
         TabIndex        =   14
         Top             =   300
         Width           =   975
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu fileMenu 
         Caption         =   "&Close"
         Index           =   0
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu optmnu 
         Caption         =   "&Add..."
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Delete"
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Modify..."
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Reports"
      Index           =   2
      Begin VB.Menu rpt 
         Caption         =   "&Promotion Reports"
         Index           =   0
      End
   End
End
Attribute VB_Name = "frmPromotion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' ****************************************************************
' dc-mod APP-2019  2015-02-24  Promotions - RuntimeOverflow
' ****************************************************************

Dim Loading             As Boolean
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub cmbPackage_KeyPress(KeyAscii As Integer)
Dim txtSQL$

    If KeyAscii = 13 Then
        If cmbPackage.ListIndex >= 0 Then Exit Sub
        If Len(Trim$(cmbPackage.Text)) <= 0 Then Exit Sub
        txtSQL$ = "SELECT package_id, '(#' + convert(varchar(6), package_id) + ') ' + rtrim(pckg_description) + ' (' + status + ')' FROM dbo.package_header_view WHERE pckg_description LIKE '" & Trim$(FixQuote(cmbPackage.Text)) & "%' AND pckg_type <> 1 ORDER BY pckg_description"
        Call LoadBox_wText(cmbPackage, txtSQL$, 1, vALL)
    End If
End Sub

Private Sub cmbPackage_LostFocus()
Dim txtSQL$

    If cmbPackage.ListIndex >= 0 Then Exit Sub
    If Len(Trim$(cmbPackage.Text)) <= 0 Then Exit Sub
    txtSQL$ = "SELECT package_id, '(#' + convert(varchar(6), package_id) + ') ' + rtrim(pckg_description) + ' (' + status + ')' FROM dbo.package_header_view WHERE pckg_description LIKE '" & Trim$(FixQuote(cmbPackage.Text)) & "%' AND pckg_type <> 1 ORDER BY pckg_description"
    Call LoadBox_wText(cmbPackage, txtSQL$, 1, vALL)
End Sub

Private Sub cmdCust_Click()
Dim txtSQL$

    'Display customer selection screen
    lblCust.Caption = ""
    lblCust.Tag = ""
    LoadVBForm frmFindRef
    frmFindRef.optRef(0).Value = True
    frmFindRef.optRef(1).enabled = False
    gCHANGE = False
    frmFindRef.Show vbModal
    If gCHANGE = True Then
        If Val(frmFindRef.Tag) > 0 Then
            lblCust.Caption = Trim(frmFindRef.txtItem(0).Text)
            lblCust.Tag = Val(frmFindRef.Tag)
        End If
       Unload frmFindRef
       Set frmFindRef = Nothing
    End If
End Sub

Private Sub cmdExit_Click()
    Call fileMenu_Click(0)
End Sub
Private Sub cmdFind_Click()
    Call LoadPromo(0)
End Sub
Private Sub fileMenu_Click(Index As Integer)
    Select Case Index:
        Case 0: 'Close
            Unload Me
    End Select
End Sub
Private Sub Form_Activate()
    On Error Resume Next
    
    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If
    Me.optmnu(0).enabled = prvModify
    Me.optmnu(1).enabled = prvDelete
    Me.optmnu(2).enabled = prvModify
    
End Sub
Private Sub Form_Load()
Dim txtSQL$

    Loading = True
    
    'Load Companies
    txtSQL$ = "SELECT company_code, company_name FROM dbo.company (nolock) ORDER BY company_name"
    Call LoadBox_wText(cmbCompany, txtSQL$, 0, vALL)
        
    'Load Customer Markets
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE id > 0 AND type = 'CUSTOMER MARKET' ORDER BY description"
    Call LoadBox_wText(cmbCustMarket, txtSQL$, 0, vALL)
                
    'Load promotion types
    txtSQL$ = "SELECT id, description from dbo.lookup (nolock) where type = 'PROMOTION TYPE' AND id > 0"
    Call LoadBox_wText(cmbPromoType, txtSQL$, 0, vALL)
    
    'Load Promotion Status
    cmbPromoStatus.clear
    cmbPromoStatus.AddItem "[All]", 0
    cmbPromoStatus.AddItem "Open", 1
    cmbPromoStatus.AddItem "Closed", 2
    cmbPromoStatus.ListIndex = 1
    
    'Initialise Package combo box
    cmbPackage.clear
    cmbPackage.AddItem vALL, 0
    cmbPackage.ItemData(0) = 0
    cmbPackage.ListIndex = 0
    
    'setup grid
    grdPromotion.Cols = 6
    grdPromotion.ColWidth(0) = 100      'Empty field (Hidden)
    grdPromotion.ColWidth(1) = 1000     'Promotion Number
    grdPromotion.ColWidth(2) = 2200     'Promotion Code
    grdPromotion.ColWidth(3) = 6900     'Description
    grdPromotion.ColAlignment(3) = flexAlignLeftCenter
    grdPromotion.ColWidth(4) = 1500     'Promotion Type
    grdPromotion.ColWidth(5) = 600      'Status

    Loading = False
    
    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub grdPromotion_DblClick()
    If prvModify Then
        Call optmnu_Click(2)
    End If
End Sub

Private Sub grdPromotion_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
    If Button = vbRightButton Then
        PopupMenu mnu(1)
    End If
End Sub
Private Sub optmnu_Click(Index As Integer)
Dim result As VbMsgBoxResult
Dim txtSQL$
' dc-mod APP-2019
Dim intSelectedPromo As Long 'Promo number of selected row
' end
Dim i As Integer

    Select Case Index
    Case 0: ' Add Promotion
        gMODIFY2 = False
        LoadVBForm frmAddPromotion
        frmAddPromotion.lblPromo.Visible = False
        frmAddPromotion.txtPromo.Visible = False
        frmAddPromotion.Show vbModal

        If gCHANGE Then
            gCHANGE = False
        End If
        intSelectedPromo = Val(frmAddPromotion.Tag)
        If intSelectedPromo <= 0 Then
            Exit Sub    'Didn't add - Avoid reloading info.
        End If
        Unload frmAddPromotion
        
    Case 1: ' Delete Promotion
        If Val(Trim$(grdPromotion.TextMatrix(grdPromotion.row, 1))) <= 0 Then Exit Sub
        
        result = MsgBox("Are you sure you want to delete the Promotion : [" & Trim$(grdPromotion.TextMatrix(grdPromotion.row, 3)) & "] ?", vbOKCancel, GetAppTitle)
    
        If result = vbOK Then
            If grdPromotion.row < grdPromotion.Rows - 1 Then
                intSelectedPromo = Val(grdPromotion.TextMatrix(grdPromotion.row + 1, 1))
            ElseIf grdPromotion.row > 1 Then
                intSelectedPromo = Val(grdPromotion.TextMatrix(grdPromotion.row - 1, 1))
            End If
            txtSQL$ = "DELETE FROM dbo.promotion WHERE promotion_number = " & Val(Trim$(grdPromotion.TextMatrix(grdPromotion.row, 1))) & ""
            txtSQL$ = txtSQL$ & "; DELETE FROM dbo.promotion_dates WHERE promotion_number = " & Val(Trim$(grdPromotion.TextMatrix(grdPromotion.row, 1))) & ""
            If ATTEMPT(0, TRANSACTION, txtSQL$, True) Then
                Call MsgBox("Promotion [" & Trim$(grdPromotion.TextMatrix(grdPromotion.row, 3)) & "] has been deleted!", vbOKOnly, "Promotion Deleted!")
            Else
                Call MsgBox("Promotion [" & Trim$(grdPromotion.TextMatrix(grdPromotion.row, 3)) & "] has not been deleted!", vbOKOnly + vbCritical, GetAppTitle)
            End If
        Else
            Exit Sub    'Avoid reloading info.
        End If
        
    Case 2: ' Modify Promotion
        If Val(Trim$(grdPromotion.TextMatrix(grdPromotion.row, 1))) <= 0 Then Exit Sub
        
        gMODIFY2 = True
        LoadVBForm frmAddPromotion
        frmAddPromotion.txtPromo.Text = Val(grdPromotion.TextMatrix(grdPromotion.row, 1))
        frmAddPromotion.Tag = Val(grdPromotion.TextMatrix(grdPromotion.row, 1))
        intSelectedPromo = Val(grdPromotion.TextMatrix(grdPromotion.row, 1))
        frmAddPromotion.txt(0).Text = Trim$(grdPromotion.TextMatrix(grdPromotion.row, 2))
        frmAddPromotion.Show vbModal
        If gCHANGE Then
            gCHANGE = False
        Else
            Exit Sub    'Avoid reloading info.
        End If
        gMODIFY2 = False
        Unload frmAddPromotion

    End Select
    'Reload promotion table
    Call LoadPromo(intSelectedPromo)
End Sub
Private Function LoadPromo(intSelectedPromo)
Dim txtSQL$
Dim rcds&
Dim i As Integer

    txtSQL$ = "SELECT 0, promotion.promotion_number, promotion.sale_code, promotion.description, lookup.description as promo_type, promotion.promotion_status FROM dbo.promotion, dbo.lookup WHERE lookup.type = 'PROMOTION TYPE' AND lookup.id = promotion.promo_type"
    If cmbCompany.ListIndex > 0 Then
        txtSQL$ = txtSQL$ & " AND company_code = " & cmbCompany.ItemData(cmbCompany.ListIndex)
    End If
    If cmbCustMarket.ListIndex > 0 Then
        txtSQL$ = txtSQL$ & " AND market_code = '" & cmbCustMarket.ItemData(cmbCustMarket.ListIndex) & "'"
    End If
    If cmbPromoType.ListIndex > 0 Then
        txtSQL$ = txtSQL$ & " AND promotion.promo_type = " & cmbPromoType.ItemData(cmbPromoType.ListIndex)
    Else
        txtSQL$ = txtSQL$ & " AND promotion.promo_type IN (1, 2, 3)"
    End If
    If Trim$(txtPromoCode.Text) <> "" Then
        txtSQL$ = txtSQL$ & " AND promotion.sale_code LIKE '%" & Trim$(FixQuote(txtPromoCode)) & "%'"
    End If
    If Trim$(txtPromoDesc.Text) <> "" Then
        txtSQL$ = txtSQL$ & " AND promotion.description LIKE '%" & Trim$(FixQuote(txtPromoDesc)) & "%'"
    End If
    Select Case cmbPromoStatus.ListIndex
    Case 1: 'Open
        txtSQL$ = txtSQL$ & " AND promotion.promotion_status = 1"
    Case 2: 'Closed
        txtSQL$ = txtSQL$ & " AND promotion.promotion_status = 0"
    End Select
    If Trim$(txtPromoNo.Text) <> "" Then
        txtSQL$ = txtSQL$ & " AND promotion.promotion_number = " & Trim$(txtPromoNo)
    End If
    If Trim$(lblCust.Tag) <> "" Then
        txtSQL$ = txtSQL$ & " AND " + CStr(lblCust.Tag) + " IN (SELECT value FROM dbo.udf_split(promotion.customer_id, ',')) "
    End If
    If cmbPackage.ItemData(cmbPackage.ListIndex) > 0 Then
        txtSQL$ = txtSQL$ & " AND " + CStr(cmbPackage.ItemData(cmbPackage.ListIndex)) + " IN (SELECT value FROM dbo.udf_split(promotion.package_id, ',')) "
    End If
    txtSQL$ = txtSQL$ & " GROUP BY promotion.promotion_number, promotion.description, lookup.description, lookup.type, lookup.id, company_code, market_code, promotion.promo_type, promotion.sale_code, promotion.description, promotion.promotion_status" & _
        " ORDER BY promotion.sale_code"
        
    Call CLEARGrid(grdPromotion, "Promotion#" & vbTab & "Promo/Special Fare Code" & vbTab & "Description" & vbTab & "Type" & vbTab & "Status")
    'Call LoadGrid(grdPromotion, txtSQL$, "Promotion#" & vbTab & "Promotion/Special Fare Code" & vbTab & "Description" & vbTab & "Type" & vbTab & "Status")
    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
    If rcds& > 0 Then
        grdPromotion.Redraw = False
        grdPromotion.Rows = rcds& + 1
        i = 1
        Do Until RECSET(0).EOF
            grdPromotion.TextMatrix(i, 1) = RECSET(0)("promotion_number")
            grdPromotion.TextMatrix(i, 2) = RECSET(0)("sale_code")
            grdPromotion.TextMatrix(i, 3) = RECSET(0)("description")
            grdPromotion.TextMatrix(i, 4) = RECSET(0)("promo_type")
            If RECSET(0)("promotion_status") = "1" Then
                grdPromotion.TextMatrix(i, 5) = "Open"
            Else
                grdPromotion.TextMatrix(i, 5) = "Closed"
            End If
            i = i + 1
            RECSET(0).MoveNext
        Loop
        grdPromotion.Redraw = True
        'pgh Mod907 01.08.2006 - Scroll to selected promo number after refreshing screen.
        If intSelectedPromo > 0 Then
            For i = 1 To grdPromotion.Rows - 1   'Search for last edited item.
                If grdPromotion.TextMatrix(i, 1) = intSelectedPromo Then
                    If i > 4 Then   'Put selected row in middle of screen instead of top.
                        grdPromotion.TopRow = i - 4
                    Else
                        grdPromotion.TopRow = 1
                    End If
                    grdPromotion.row = i
                    grdPromotion.col = 1
                    grdPromotion.ColSel = grdPromotion.Cols - 1
                    Exit For
                End If
            Next
        Else
            grdPromotion.TopRow = 1
            grdPromotion.row = 1
            grdPromotion.col = 1
        End If
    End If

End Function
Private Sub rpt_Click(Index As Integer)
    frmPromotionRpts.Show vbModal
End Sub

Private Sub txtPromoNo_KeyPress(KeyAscii As Integer)
    If KeyAscii <> 13 And KeyAscii <> 8 Then
        'Numeric only
        'Allow Backspace key
        If KeyAscii = 8 Then
            Exit Sub
        End If
        'Only allow numbers between 0 and 9
        If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
    End If
End Sub
