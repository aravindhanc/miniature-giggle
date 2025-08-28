VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form frmGST 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "GST/VAT"
   ClientHeight    =   5820
   ClientLeft      =   1785
   ClientTop       =   1845
   ClientWidth     =   9885
   ForeColor       =   &H80000008&
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   5820
   ScaleWidth      =   9885
   ShowInTaskbar   =   0   'False
   Begin MSComctlLib.ListView lstGST 
      Height          =   4695
      Left            =   0
      TabIndex        =   1
      Top             =   480
      Width           =   9615
      _ExtentX        =   16960
      _ExtentY        =   8281
      View            =   3
      LabelWrap       =   -1  'True
      HideSelection   =   0   'False
      AllowReorder    =   -1  'True
      FullRowSelect   =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      NumItems        =   0
   End
   Begin VB.CommandButton btnClose 
      Caption         =   "&Close"
      Height          =   375
      Left            =   8520
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   5280
      Width           =   1095
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "&List of GST/VAT:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1935
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Print"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu edtmnu 
         Caption         =   "&Add ..."
         Index           =   0
      End
      Begin VB.Menu edtmnu 
         Caption         =   "&Delete"
         Index           =   1
      End
      Begin VB.Menu edtmnu 
         Caption         =   "&Modify ..."
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmGST"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim clp$
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean

Private Sub btnClose_Click()
    Call flemnu_Click(2)
End Sub
Private Sub btnsel_Click(Index As Integer)
    Call edtmnu_Click(Index)
End Sub
Private Sub edtmnu_Click(Index As Integer)
Dim i As Integer
Dim txtSQL$
Dim state As Integer
    
    Select Case Index
    Case 0:   'add row
        gMODIFY = False
        LoadVBForm frmAddGST
        frmAddGST.Caption = "Add " & frmAddGST.Caption
        frmAddGST.Show vbModal  'modal
        If gCHANGE Then
            lstGST.ListItems.Add , , frmAddGST.cmbCnty.Text
            If frmAddGST.cmbState.ListIndex > -1 Then
                state = frmAddGST.cmbState.ItemData(frmAddGST.cmbState.ListIndex)
            Else
                state = 0
            End If
            lstGST.ListItems(lstGST.ListItems.count).Tag = frmAddGST.cmbCnty.ItemData(frmAddGST.cmbCnty.ListIndex) & "|" & state
            lstGST.ListItems(lstGST.ListItems.count).subItems(1) = Trim$(frmAddGST.cmbState.Text)
            lstGST.ListItems(lstGST.ListItems.count).subItems(2) = Format(frmAddGST.dteBegin.Value, gDateFmt)
            lstGST.ListItems(lstGST.ListItems.count).subItems(3) = Val(frmAddGST.txtItem(0).Text) & "%"
            lstGST.ListItems(lstGST.ListItems.count).subItems(4) = Format(frmAddGST.txtItem(1).Text)
            Unload frmAddGST
        End If

    Case 1:   'delete row
        If lstGST.SelectedItem Is Nothing Then Exit Sub
        
        If MsgBox("Are you absolutely sure you want to continue with the Deletion ?", vbYesNo, GetAppTitle) = vbNo Then Exit Sub
        
        'delete data
        txtSQL$ = "DELETE FROM gst_vat WHERE country_id = " & Split(lstGST.SelectedItem.Tag, "|")(0) & " AND state_id = " & Val(Split(lstGST.SelectedItem.Tag, "|")(1)) & " AND begin_date = '" & lstGST.SelectedItem.subItems(2) & "'"
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then Exit Sub
        
        lstGST.ListItems.Remove lstGST.SelectedItem.Index
        
    Case 2:   'gMODIFY row
        If lstGST.SelectedItem Is Nothing Then Exit Sub
        
        gMODIFY = True
        LoadVBForm frmAddGST
        frmAddGST.Caption = "Modify " & frmAddGST.Caption
        
        Call ChooseItem(frmAddGST.cmbCnty, Split(lstGST.SelectedItem.Tag, "|")(0))
        frmAddGST.cmbCnty.Tag = Split(lstGST.SelectedItem.Tag, "|")(0)
        Call ChooseItem(frmAddGST.cmbState, Val(Split(lstGST.SelectedItem.Tag, "|")(1)))
        frmAddGST.cmbState.Tag = Val(Split(lstGST.SelectedItem.Tag, "|")(1))
        frmAddGST.dteBegin.Value = lstGST.SelectedItem.subItems(2)
        frmAddGST.dteBegin.Tag = lstGST.SelectedItem.subItems(2)
        frmAddGST.txtItem(0).Text = Val(Left$(lstGST.SelectedItem.subItems(3), Len(lstGST.SelectedItem.subItems(3)) - 1))
        frmAddGST.txtItem(1).Text = lstGST.SelectedItem.subItems(4)
        frmAddGST.Show vbModal  'modal
        If gCHANGE Then
            If frmAddGST.cmbState.ListIndex > -1 Then
                state = frmAddGST.cmbState.ItemData(frmAddGST.cmbState.ListIndex)
            Else
                state = 0
            End If
            lstGST.SelectedItem.Tag = frmAddGST.cmbCnty.ItemData(frmAddGST.cmbCnty.ListIndex) & "|" & state
            lstGST.SelectedItem.Text = frmAddGST.cmbCnty.Text
            lstGST.ListItems(lstGST.SelectedItem.Index).subItems(1) = Trim$(frmAddGST.cmbState.Text)
            lstGST.ListItems(lstGST.SelectedItem.Index).subItems(2) = Format(frmAddGST.dteBegin.Value, gDateFmt)
            lstGST.ListItems(lstGST.SelectedItem.Index).subItems(3) = Val(frmAddGST.txtItem(0).Text) & "%"
            lstGST.ListItems(lstGST.SelectedItem.Index).subItems(4) = Format(frmAddGST.txtItem(1).Text)
            Unload frmAddGST
        End If
        
    End Select

End Sub

Private Sub flemnu_Click(Index As Integer)
Dim frmTxt$
Dim frmGrpTxt$
Dim sort() As String
Dim param() As String
Dim subfrmTxt() As String
Dim rptTitle As String
Dim rptName As String

Select Case Index

    Case 0: 'print
        frmTxt = ""
        ReDim param(0)
        ReDim sort(0)
        ReDim subfrmTxt(0)
        frmGrpTxt = ""
        rptTitle = "List of GST/VAT"
        rptName = gRPTDIR & "gst.rpt"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    Case 2: 'unload me
        Unload Me
        Exit Sub
        
    End Select
    
End Sub
Private Sub Form_Activate()
    On Error Resume Next
    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If
    Me.edtmnu(0).enabled = prvModify
    Me.edtmnu(2).enabled = prvModify
    Me.edtmnu(1).enabled = prvDelete
End Sub
Private Sub Form_Load()
Dim i As Integer
Dim txtSQL$
    'initialize listview
    lstGST.ColumnHeaders.Add , , "Country", 1900
    lstGST.ColumnHeaders.Add , , "State", 1900
    lstGST.ColumnHeaders.Add , , "Begin Date", 1200
    lstGST.ColumnHeaders.Add , , "GST/VAT %"
    lstGST.ColumnHeaders.Add , , "Comments", 3000
    
    txtSQL$ = "SELECT gst_vat.country_id, country.country_name, gst_vat.state_id, IsNull(state_view.state_name, 'ALL') as state_name, begin_date, gst_vat, comments FROM gst_vat LEFT JOIN country on gst_vat.country_id = country.country_id LEFT JOIN state_view on gst_vat.country_id = state_view.country_id AND gst_vat.state_id = state_view.state_id ORDER BY country.country_name, state_view.state_name, begin_date DESC"
    If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
        Do Until RECSET(0).EOF
            lstGST.ListItems.Add , , RECSET(0)("country_name")
            lstGST.ListItems(lstGST.ListItems.count).Tag = RECSET(0)("country_id") & "|" & RECSET(0)("state_id")
            lstGST.ListItems(lstGST.ListItems.count).subItems(1) = RECSET(0)("state_name")
            lstGST.ListItems(lstGST.ListItems.count).subItems(2) = Format(RECSET(0)("begin_date"), gDateFmt)
            lstGST.ListItems(lstGST.ListItems.count).subItems(3) = (RECSET(0)("gst_vat") * 100) & "%"
            lstGST.ListItems(lstGST.ListItems.count).subItems(4) = Format(RECSET(0)("comments"))
            RECSET(0).MoveNext
        Loop
    End If
End Sub
Private Sub grdDict_DblClick()
    If prvModify Then Call edtmnu_Click(2)
End Sub
Private Sub lstGST_BeforeLabelEdit(Cancel As Integer)
    Cancel = True
End Sub
Private Sub lstGST_DblClick()
    If prvModify Then Call edtmnu_Click(2)
End Sub
Private Sub lstGST_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
    If Button = vbRightButton Then PopupMenu mnu(1)
End Sub

