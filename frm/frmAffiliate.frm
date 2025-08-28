VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmAffiliate 
   Caption         =   "Affiliates"
   ClientHeight    =   8100
   ClientLeft      =   225
   ClientTop       =   855
   ClientWidth     =   9765
   LinkTopic       =   "Form1"
   ScaleHeight     =   8100
   ScaleWidth      =   9765
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fme 
      Caption         =   "Address Details"
      Height          =   2415
      Index           =   1
      Left            =   480
      TabIndex        =   18
      Top             =   5160
      Width           =   8775
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Enabled         =   0   'False
         Height          =   285
         Index           =   9
         Left            =   5760
         MaxLength       =   50
         TabIndex        =   27
         Top             =   1800
         Width           =   2220
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Enabled         =   0   'False
         Height          =   285
         Index           =   8
         Left            =   1800
         MaxLength       =   50
         TabIndex        =   26
         Top             =   1800
         Width           =   2775
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Enabled         =   0   'False
         Height          =   285
         Index           =   5
         Left            =   1800
         MaxLength       =   50
         TabIndex        =   5
         Top             =   1080
         Width           =   6165
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Enabled         =   0   'False
         Height          =   285
         Index           =   4
         Left            =   1800
         MaxLength       =   50
         TabIndex        =   4
         Top             =   720
         Width           =   6165
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Enabled         =   0   'False
         Height          =   285
         Index           =   3
         Left            =   1800
         MaxLength       =   50
         TabIndex        =   3
         Top             =   360
         Width           =   6165
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Enabled         =   0   'False
         Height          =   285
         Index           =   6
         Left            =   1800
         MaxLength       =   50
         TabIndex        =   6
         Top             =   1440
         Width           =   3285
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Enabled         =   0   'False
         Height          =   285
         Index           =   7
         Left            =   6480
         MaxLength       =   50
         TabIndex        =   7
         Top             =   1440
         Width           =   1485
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Address Line 1:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   5
         Left            =   360
         TabIndex        =   25
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Address Line 3:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   6
         Left            =   360
         TabIndex        =   24
         Top             =   1080
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Address Line 2:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   7
         Left            =   360
         TabIndex        =   23
         Top             =   720
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "City:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   8
         Left            =   360
         TabIndex        =   22
         Top             =   1440
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "ZIP/Postcode:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   9
         Left            =   5040
         TabIndex        =   21
         Top             =   1440
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Country:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   10
         Left            =   360
         TabIndex        =   20
         Top             =   1800
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "State:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   11
         Left            =   4680
         TabIndex        =   19
         Top             =   1800
         Width           =   975
      End
   End
   Begin VB.Frame fme 
      Caption         =   "Contact Details"
      Height          =   1335
      Index           =   0
      Left            =   480
      TabIndex        =   14
      Top             =   3720
      Width           =   8775
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Enabled         =   0   'False
         Height          =   285
         Index           =   0
         Left            =   1800
         MaxLength       =   50
         TabIndex        =   0
         Top             =   360
         Width           =   6165
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Enabled         =   0   'False
         Height          =   285
         Index           =   2
         Left            =   6240
         MaxLength       =   50
         TabIndex        =   2
         Top             =   720
         Width           =   1725
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Enabled         =   0   'False
         Height          =   285
         Index           =   1
         Left            =   1800
         MaxLength       =   50
         TabIndex        =   1
         Top             =   720
         Width           =   3405
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Phone:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   2
         Left            =   5400
         TabIndex        =   17
         Top             =   720
         Width           =   735
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Email:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   3
         Left            =   360
         TabIndex        =   16
         Top             =   720
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Name:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   1
         Left            =   360
         TabIndex        =   15
         Top             =   360
         Width           =   1335
      End
   End
   Begin VB.CommandButton btnMain 
      Caption         =   "Close"
      Height          =   375
      Index           =   3
      Left            =   8160
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   3120
      Width           =   1095
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Add ..."
      Height          =   315
      Index           =   0
      Left            =   840
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   3120
      Width           =   1095
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Delete"
      Height          =   315
      Index           =   1
      Left            =   3000
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   3120
      Width           =   1095
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Modify ..."
      Height          =   315
      Index           =   2
      Left            =   5160
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   3120
      Width           =   1095
   End
   Begin MSFlexGridLib.MSFlexGrid grdLdr 
      Height          =   2535
      Left            =   360
      TabIndex        =   8
      Top             =   480
      Width           =   8940
      _ExtentX        =   15769
      _ExtentY        =   4471
      _Version        =   393216
      AllowUserResizing=   3
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   12840
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   0
      X2              =   12840
      Y1              =   15
      Y2              =   15
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Select an Affiliate:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   99
      Left            =   360
      TabIndex        =   9
      Top             =   240
      Width           =   1695
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Open"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Find ..."
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   3
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu ldrmnu 
         Caption         =   "&Add ..."
         Index           =   0
      End
      Begin VB.Menu ldrmnu 
         Caption         =   "&Delete"
         Index           =   1
      End
      Begin VB.Menu ldrmnu 
         Caption         =   "&Modify ..."
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Sort"
      Index           =   2
      Begin VB.Menu srtmnu 
         Caption         =   "By &Name"
         Index           =   0
      End
      Begin VB.Menu srtmnu 
         Caption         =   "By &Status"
         Index           =   1
      End
   End
End
Attribute VB_Name = "frmAffiliate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' dc-mod #749       2013-06-05 change clipcontrols to true in order for screen repaint correctly in windows 7
' kt-mod APP-4610   2017-02-20 Odyssey Admin - Affiliate Customer Market
' kt-mod APP-4574   2017-03-03  UK Office to use Affiliate process, several changes required

Option Explicit

Dim saveFindTxt     As String
Dim clp             As String
Dim prvRead         As Boolean
Dim prvModify       As Boolean
Dim prvDelete       As Boolean
Const FLDS          As Integer = 9       'Number of text box fields to update

Public lFormHeight  As Long
Public lFormWidth   As Long

Private Sub AddToGrid()
Dim i As Integer
Dim clp As String

    If grdLdr.Rows > 2 Then
        grdLdr.Rows = grdLdr.Rows + 1
    Else
        If grdLdr.Rows = 1 Then
            grdLdr.Rows = 2
        End If
    End If
    
    grdLdr.RowData(grdLdr.Rows - 1) = frmAddAffiliate.Tag
    clp = frmAddAffiliate.Tag & vbTab & frmAddAffiliate.txtItem(0).Text & vbTab & frmAddAffiliate.cmbPaymentType.Text & vbTab & frmAddAffiliate.txtItem(1).Text
    If frmAddAffiliate.chkAffiliateNoRequired.Value = 1 Then
        clp = clp & vbTab & "Yes"
    Else
        clp = clp & vbTab & "No"
    End If
    If frmAddAffiliate.chkStatus.Value = 1 Then
        clp = clp & vbTab & "Yes"
    Else
        clp = clp & vbTab & "No"
    End If
    
    grdLdr.row = grdLdr.Rows - 1
    grdLdr.TopRow = grdLdr.Rows - 1
    grdLdr.col = 1
    grdLdr.ColSel = grdLdr.Cols - 1
    grdLdr.clip = clp
    Call grdLdr_click
End Sub

Private Sub btnMain_click(Index As Integer)
    Call flemnu_Click(Index)
End Sub

Private Sub btnsel_Click(Index As Integer)
    Call ldrmnu_click(Index)
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim i As Integer
Dim rcom As String
Dim cib     As New clsInputBox
Dim m       As VbMsgBoxResult

    Select Case Index
    Case 0: 'open
        gCHANGE = False
        With cib
            .BoxCaption = "Open Affiliate Info"
            .BoxPromptText = "Enter Affiliate ID #:"
            .BoxDataType = ibxLongInteger
            .InputBoxValue "", rcom, m
        End With
        If m <> vbCancel Then
            saveFindTxt = "SELECT AffiliateId, AffiliateId as id, AffiliateName as name, PaymentTypeDisplay as ptype, AffiliateCommissionRate as rate, AffiliateNumberRequiredDisplay as isrequire, StatusDisplay as status FROM [dbo].[affiliate_view] (nolock) WHERE AffiliateId = " & rcom
            Call LoadLDR(saveFindTxt)
            mnu(2).enabled = True
            For i = 0 To FLDS
                txtItem(i).Text = ""
            Next i
            Call grdLdr_click
        End If
    Case 1:   'find
        gCHANGE = False
        gCHANGE = False
        With cib
            .BoxCaption = "Open Affiliate Info"
            .BoxPromptText = "Enter Affiliate Name:"
            .BoxDataType = ibxText
            .InputBoxValue "", rcom, m
        End With
        If m <> vbCancel Then
            saveFindTxt = "SELECT AffiliateId, AffiliateId as id, AffiliateName as name, PaymentTypeDisplay as ptype, AffiliateCommissionRate as rate, AffiliateNumberRequiredDisplay as isrequire, StatusDisplay as status FROM [dbo].[affiliate_view] (nolock) WHERE AffiliateName LIKE '%" & rcom & "%'"
            Call LoadLDR(saveFindTxt)
            mnu(2).enabled = True
            For i = 0 To FLDS
                txtItem(i).Text = ""
            Next i
            Call grdLdr_click
        End If
    Case 3:   'exit
        Unload Me
    End Select

End Sub

Private Sub Form_Activate()
    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If
    
    Me.btnsel(0).enabled = prvModify
    Me.btnsel(2).enabled = prvModify
    Me.ldrmnu(0).enabled = prvModify
    Me.ldrmnu(2).enabled = prvModify
    'Me.commnu(0).enabled = prvRead
    Me.btnsel(1).enabled = prvDelete
    Me.ldrmnu(1).enabled = prvDelete
    'Me.rptmnu(9).Visible = secUsrAdmin
    'Me.rptmnu(1).Visible = secUsrAdmin
    
End Sub

Private Sub Form_Initialize()
' TODO

End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If TypeOf Screen.ActiveControl Is TextBox Then
        KeyAscii = 0
    End If
End Sub

Private Sub Form_Load()
Dim i As Integer
    
    'initialize grid
    grdLdr.Cols = 7
    grdLdr.row = 0
    
    grdLdr.ColWidth(0) = 0
    grdLdr.ColWidth(1) = 700
    grdLdr.ColWidth(2) = 2750
    grdLdr.ColWidth(3) = 1250   'Payment Type
    grdLdr.ColWidth(4) = 1450   'Commission Rate
    grdLdr.ColWidth(5) = 1750   'Affiliate No. Required
    grdLdr.ColWidth(6) = 900   'Status
    
    clp = "ID" & vbTab & "Name" & vbTab & "Payment Type" & vbTab & "Commission Rate" & vbTab & "Affiliate No. Required" & vbTab & "Is Active?"
    grdLdr.col = 1
    grdLdr.ColSel = 6
    grdLdr.clip = clp
    
    grdLdr.row = 1
    
    'setup tab strip control
    'fme(1).enabled = True
    'fme(1).Visible = True
    'For i = 2 To TabStrip1.tabs.count
    '    fme(i).enabled = False
    '    fme(i).Visible = False
    'Next i
    'fme(1).ZOrder 0
    
    'lblWebLogin.Caption = ""
     mnu(2).enabled = False
        
    Call InitForm(Me)
    
    DoEvents
    Me.Refresh
                
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub grdLdr_click()
Dim i As Integer
Dim txtSQL As String
Dim rcds&

    grdLdr.col = 1
    If grdLdr.rowsel <= 1 Then
        grdLdr.row = grdLdr.rowsel
    End If
    If Len(Trim(grdLdr.Text)) = 0 Then Exit Sub

    'hide sales rep areas
    'lbl(14).Visible = False
    'txtItem(50).Visible = False
    
    'highlight row
    grdLdr.col = grdLdr.Cols - 1
    grdLdr.ColSel = 1
    
    'NB - When adding fields to the query always have the text boxes first, then list boxes, then checkboxes.
    ' Remember to increment constant variable FLDS
    txtSQL = "select [ContactName],[EmailAddress],[ContactPhone],[Street1],[Street2], "
    txtSQL = txtSQL & "[Street3],[Suburb],[Postcode],[Country],[State],[customer_market]"
    txtSQL = txtSQL & "from [dbo].[affiliate_view] (nolock) where affiliateid = " & grdLdr.RowData(grdLdr.row)
    If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
    
        For i = 0 To FLDS
            If vb6IsNull(RECSET(0).fields(i).Value) Then
                txtItem(i).Text = ""
            Else
                If RECSET(0).fields(i).Type = adDBTimeStamp Then
                    txtItem(i).Text = Format(RECSET(0).fields(i).Value, "dd mmm yyyy hh:mm:ss")
                Else
                    txtItem(i).Text = RECSET(0).fields(i).Value
                End If
            End If
        Next i
    
    End If

End Sub

Private Sub grdLdr_DblClick()
        
    grdLdr.row = grdLdr.rowsel
    grdLdr.col = 1
    
    If Len(Trim(grdLdr.Text)) <= 0 Then
        flemnu_Click (0)                            'execute find function
    Else
        If prvModify Then Call ldrmnu_click(2)      'modify
    End If
    
End Sub

Private Sub ldrmnu_click(Index As Integer)
Dim clip As String
Dim i As Integer
Dim txtSQL As String
Dim result As VbMsgBoxResult
    
    gCHANGE = False

    Select Case Index
    Case 0:   'add
        gMODIFY = False
        LoadVBForm frmAddAffiliate
        frmAddAffiliate.Caption = "Add " & frmAddAffiliate.Caption

        frmAddAffiliate.Show vbModal
        If gCHANGE Then
            Call AddToGrid
        End If
        Unload frmAddAffiliate
        Set frmAddAffiliate = Nothing
    Case 1:   'delete
        If Val(Trim$(grdLdr.TextMatrix(grdLdr.row, 1))) <= 0 Then Exit Sub
        
        result = MsgBox("Are you sure you want to delete the Affiliate : [" & Trim$(grdLdr.TextMatrix(grdLdr.row, 2)) & "] ?", vbOKCancel, GetAppTitle)
        If result = vbOK Then
            ' APP-4574 Start
            txtSQL$ = "Delete AffiliateMarkets where AffiliateID = " & Val(Trim$(grdLdr.TextMatrix(grdLdr.row, 1))) & "; "
            txtSQL$ = txtSQL$ & "DELETE FROM dbo.Affiliate WHERE AffiliateId = " & Val(Trim$(grdLdr.TextMatrix(grdLdr.row, 1))) & ""
            ' APP-4574 End
            If ATTEMPT(0, TRANSACTION, txtSQL$, True) Then
                Call MsgBox("Affiliate [" & Trim$(grdLdr.TextMatrix(grdLdr.row, 2)) & "] has been deleted!", vbOKOnly, "Affiliate Deleted!")
            Else
                Call MsgBox("Affiliate [" & Trim$(grdLdr.TextMatrix(grdLdr.row, 2)) & "] has not been deleted!", vbOKOnly + vbCritical, GetAppTitle)
            End If
            Call LoadLDR(saveFindTxt)
        Else
            Exit Sub    'Avoid reloading info.
        End If
    Case 2:   'modify
        grdLdr.row = grdLdr.rowsel
        grdLdr.col = 1
        If Len(Trim(grdLdr.Text)) = 0 Then Exit Sub
        
        gMODIFY = True
        LoadVBForm frmAddAffiliate
        frmAddAffiliate.Tag = grdLdr.TextMatrix(grdLdr.row, 1)
        frmAddAffiliate.Caption = "Modify " & frmAddAffiliate.Caption & " #" & frmAddAffiliate.Tag
        frmAddAffiliate.Show vbModal
        If gSAVEAS Then
            Call AddToGrid
        ElseIf gCHANGE Then
            grdLdr.row = grdLdr.rowsel
            grdLdr.col = grdLdr.Cols - 1
            grdLdr.ColSel = 1
            
            clip = frmAddAffiliate.Tag & vbTab & frmAddAffiliate.txtItem(0).Text & vbTab & frmAddAffiliate.cmbPaymentType.Text & vbTab & frmAddAffiliate.txtItem(1).Text
            If frmAddAffiliate.chkAffiliateNoRequired.Value = 1 Then
                clip = clip & vbTab & "Yes"
            Else
                clip = clip & vbTab & "No"
            End If
            If frmAddAffiliate.chkStatus.Value = 1 Then
                clip = clip & vbTab & "Yes"
            Else
                clip = clip & vbTab & "No"
            End If
            grdLdr.clip = clip

            If grdLdr.RowData(grdLdr.row) > 0 Then
                For i = 1 To grdLdr.Rows - 1
                    If grdLdr.RowData(i) = Val(frmAddAffiliate.Tag) Then
                        grdLdr.rowsel = i
                        Call grdLdr_click
                        Exit For
                    End If
                Next i
            End If
        End If
        Unload frmAddAffiliate
        Set frmAddAffiliate = Nothing
    End Select

End Sub

Private Sub LoadLDR(ByVal findTxt As String)
Dim rval As Long
Dim searchStr As String
Dim txtSQL As String
    
    txtSQL = findTxt
    If srtmnu(0).checked Then
        txtSQL = txtSQL & " order by [AffiliateName]"
    ElseIf srtmnu(1).checked Then
        txtSQL = txtSQL & " order by [Status]"
    End If

    grdLdr.Rows = 2
    rval = LoadGrid(grdLdr, txtSQL, clp)
    grdLdr.row = 1
    
End Sub

Private Sub srtmnu_Click(Index As Integer)
Dim i As Integer

    If Len(saveFindTxt) <= 0 Then
        Exit Sub
    End If
   
    For i = 0 To 1
        If srtmnu(i).checked Then
            srtmnu(i).checked = False
            Exit For
        End If
    Next i

    srtmnu(Index).checked = True
    'load travel leaders
    Call LoadLDR(saveFindTxt)
    Call grdLdr_click

End Sub

Private Sub txtItem_GotFocus(Index As Integer)
    txtItem(Index).SelStart = 0
    txtItem(Index).SelLength = Len(txtItem(Index))
End Sub

