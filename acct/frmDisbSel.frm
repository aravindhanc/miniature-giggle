VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmDisbSel 
   Caption         =   "Batches"
   ClientHeight    =   8550
   ClientLeft      =   2400
   ClientTop       =   1155
   ClientWidth     =   10830
   ForeColor       =   &H80000008&
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   8550
   ScaleWidth      =   10830
   Begin VB.CommandButton btn 
      Caption         =   "Variance Report"
      Height          =   495
      Index           =   2
      Left            =   7560
      TabIndex        =   4
      Top             =   240
      Width           =   1215
   End
   Begin MSFlexGridLib.MSFlexGrid grdAll 
      Height          =   7095
      Left            =   120
      TabIndex        =   8
      Top             =   840
      Width           =   10575
      _ExtentX        =   18653
      _ExtentY        =   12515
      _Version        =   393216
      Cols            =   7
      SelectionMode   =   1
      AllowUserResizing=   3
   End
   Begin VB.CommandButton btn 
      Caption         =   "&Close"
      Height          =   375
      Index           =   5
      Left            =   9360
      TabIndex        =   7
      Top             =   240
      Width           =   1335
   End
   Begin VB.CommandButton btn 
      Caption         =   "Delete &Batch"
      Height          =   375
      Index           =   1
      Left            =   6120
      TabIndex        =   3
      Top             =   240
      Width           =   1215
   End
   Begin VB.CommandButton btn 
      Caption         =   "&New Batch"
      Height          =   375
      Index           =   0
      Left            =   4800
      TabIndex        =   2
      Top             =   240
      Width           =   1215
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Add Item To Batch"
      Height          =   375
      Index           =   0
      Left            =   2040
      TabIndex        =   5
      Top             =   8040
      Width           =   1695
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Delete Item From Batch"
      Height          =   375
      Index           =   1
      Left            =   5880
      TabIndex        =   6
      Top             =   8040
      Width           =   1935
   End
   Begin VB.ComboBox cmb 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   840
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Tag             =   "city_id"
      Top             =   240
      Width           =   3855
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Batch #:"
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   0
      Top             =   270
      Width           =   615
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   10680
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   0
      X2              =   10680
      Y1              =   15
      Y2              =   0
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&New Batch ..."
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Delete Batch"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Print"
         Enabled         =   0   'False
         Index           =   3
         Begin VB.Menu prntmnu 
            Caption         =   "&All"
            Enabled         =   0   'False
            Index           =   0
         End
         Begin VB.Menu prntmnu 
            Caption         =   "&Batch"
            Enabled         =   0   'False
            Index           =   1
         End
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   4
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   5
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu optmnu 
         Caption         =   "&Add Item to Batch..."
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Delete Item from Batch"
         Index           =   1
      End
   End
End
Attribute VB_Name = "frmDisbSel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private comp As Integer
Private Loading As Integer
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long
Private Sub btn_Click(Index As Integer)
    flemnu_Click (Index)
End Sub
Private Sub btnsel_Click(Index As Integer)
    optmnu_Click (Index)
End Sub
Private Sub cmb_Click()
Dim txtSQL$
    If Me.Tag = "CHQ" Or Me.Tag = "EFT" Or Me.Tag = "DSB" Then
        txtSQL$ = "SELECT transaction_number, transaction_number as trans, LTrim(RTrim(name)) as name, net, currency_code, LTrim(RTrim(description)) as description, journal_code, journal_type FROM disbursement_view1 WHERE batch_no = " & cmb.ItemData(cmb.ListIndex) & " ORDER BY name, transaction_number"
        Call LoadGrid(grdAll, txtSQL, "Trans #" & vbTab & "Reference" & vbTab & "Net" & vbTab & "Currency" & vbTab & "Description" & vbTab & "Journal" & vbTab & "Journal Type")
    ElseIf Me.Tag = "ARP" Then
        txtSQL$ = "SELECT trip_id, trip_id as trip, LTrim(RTrim(name)) as name, amt, currency_code FROM receivable WHERE batch_no = " & cmb.ItemData(cmb.ListIndex) & " ORDER BY name, trip_id"
        Call LoadGrid(grdAll, txtSQL, "Res#" & vbTab & "Customer" & vbTab & "Amt" & vbTab & "Currency")
    End If
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$
Dim frmTxt As String
Dim frmGrpTxt As String
Dim sort() As String
Dim param() As String
Dim subfrmTxt() As String
Dim rptTitle As String
Dim rptName As String

    Select Case Index
    Case 0:  'new
        If Me.Tag = "CHQ" Then
            LoadVBForm frmDisbFind
            frmDisbFind.Tag = 0
            frmDisbFind.lblBatchType = "CHQ"
            frmDisbFind.Show vbModal
        ElseIf Me.Tag = "EFT" Then
            LoadVBForm frmDisbFind
            frmDisbFind.Tag = 0
            frmDisbFind.lblBatchType = "EFT"
            frmDisbFind.Show vbModal
        ElseIf Me.Tag = "DSB" Then
            LoadVBForm frmDisbFind
            frmDisbFind.Tag = 0
            frmDisbFind.lblBatchType = "DSB"
            frmDisbFind.Show vbModal
        ElseIf Me.Tag = "ARP" Then
            LoadVBForm frmARFind
            frmARFind.Tag = 0
            'frmARFind.lblBatchType = "ARP"
            frmARFind.Show vbModal
        End If
     
    Case 1:     'Delete Batch
        If cmb.ListCount <= 0 Then Exit Sub
        If MsgBox("Are you sure you want to DELETE Batch # " & cmb.ItemData(cmb.ListIndex) & "?", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If
        If Me.Tag = "CHQ" Or Me.Tag = "EFT" Or Me.Tag = "DSB" Then
            txtSQL$ = "DELETE FROM disbursement WHERE batch_no = " & cmb.ItemData(cmb.ListIndex)
        ElseIf Me.Tag = "ARP" Then
            txtSQL$ = "DELETE FROM receivable WHERE batch_no = " & cmb.ItemData(cmb.ListIndex)
        End If
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            Call MsgBox("Batch cannot be deleted!", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        cmb.RemoveItem (cmb.ListIndex)
        If cmb.ListCount > 0 Then
            cmb.ListIndex = 0
        Else
            grdAll.clear
        End If
        
    Case 2:
    
        If cmb.ListCount > 0 Then
            ReDim param(1)
            param(1) = CLng(cmb.ItemData(cmb.ListIndex))
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
    
            rptTitle = "Agent Import Variance Report"
            rptName = gRPTDIR & "ARAgentImport.rpt"
        
            Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
        Else
            Call MsgBox("Batch must be selected.", vbOKOnly, GetAppTitle)
        End If
    Case 5:   'cancel
        Unload Me
    End Select

End Sub

Private Sub Form_Activate()
Dim txtSQL$
    
    Loading = False
    Select Case Me.Tag
'    Case "CHQ":     'Cheque Batches
'        With grdAll
'            .Cols = 8
'            .ColWidth(0) = 0
'            .ColWidth(1) = 700
'            .ColWidth(2) = 2400
'            .ColWidth(3) = 925
'            .ColWidth(4) = 1000
'            .ColWidth(5) = 2400
'            .ColWidth(6) = 925
'            .ColWidth(7) = 925
'        End With
'        txtSQL$ = "SELECT DISTINCT batch_no, CONVERT(varchar, batch_no) + ' - ' + creator_id FROM disbursement WHERE company_code = " & gCoID & " AND office_id = " & gOffID & " AND batch_type = 'CHQ' ORDER BY batch_no"
    
'    Case "EFT":     'EFT Batches
'        With grdAll
'            .Cols = 8
'            .ColWidth(0) = 0
'            .ColWidth(1) = 700
'            .ColWidth(2) = 2400
'            .ColWidth(3) = 925
'            .ColWidth(4) = 1000
'            .ColWidth(5) = 2400
'            .ColWidth(6) = 925
'            .ColWidth(7) = 925
'        End With
'        txtSQL$ = "SELECT DISTINCT batch_no, CONVERT(varchar, batch_no) + ' - ' + creator_id FROM disbursement WHERE company_code = " & gCoID & " AND office_id = " & gOffID & " AND batch_type = 'EFT' ORDER BY batch_no"
    
    Case "DSB":     'Disbursement Batches
        With grdAll
            .Cols = 8
            .ColWidth(0) = 0
            .ColWidth(1) = 700
            .ColWidth(2) = 2400
            .ColWidth(3) = 925
            .ColWidth(4) = 1000
            .ColWidth(5) = 2400
            .ColWidth(6) = 925
            .ColWidth(7) = 925
        End With
        txtSQL$ = "SELECT DISTINCT batch_no, CONVERT(varchar, batch_no) + ' - ' + creator_id FROM disbursement WHERE company_code = " & gCoID & " AND office_id = " & gOffID & " ORDER BY batch_no DESC"
        btn(2).Visible = False
    
    Case "ARP":     'A/R Batches
        With grdAll
            .Cols = 5
            .ColWidth(0) = 0
            .ColWidth(1) = 700
            .ColWidth(2) = 2400
            .ColWidth(3) = 925
            .ColWidth(4) = 900
        End With
        txtSQL$ = "SELECT DISTINCT batch_no, CONVERT(varchar, batch_no) + ' - ' + user_id FROM receivable WHERE company_code = " & gCoID & " AND office_id = " & gOffID & " ORDER BY batch_no DESC"
        'disable print menu options when this screen is called from Accounts Receivables
        flemnu(3).enabled = False
        prntmnu(0).enabled = False
        prntmnu(1).enabled = False
        btn(2).Visible = True
    
    End Select
    Call LoadBox(cmb, txtSQL, 0)

End Sub

Private Sub Form_Load()

    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub optmnu_Click(Index As Integer)
Dim txtSQL$
Dim i As Integer
Dim sTrans As String

    Select Case Index
    Case 0:     'Add
        If cmb.ListIndex > -1 Then
            gMODIFY = True
            
            If Me.Tag = "CHQ" Then
                LoadVBForm frmDisbFind
                frmDisbFind.Tag = cmb.ItemData(cmb.ListIndex)
                frmDisbFind.lblBatchType = "CHQ"
                frmDisbFind.Caption = "Add Transactions to [Batch " & cmb.ItemData(cmb.ListIndex) & "]"
                frmDisbFind.Show vbModal
            ElseIf Me.Tag = "EFT" Then
                LoadVBForm frmDisbFind
                frmDisbFind.Tag = cmb.ItemData(cmb.ListIndex)
                frmDisbFind.lblBatchType = "EFT"
                frmDisbFind.Caption = "Add Transactions to [Batch " & cmb.ItemData(cmb.ListIndex) & "]"
                frmDisbFind.Show vbModal
            ElseIf Me.Tag = "DSB" Then
                LoadVBForm frmDisbFind
                frmDisbFind.Tag = cmb.ItemData(cmb.ListIndex)
                frmDisbFind.lblBatchType = "DSB"
                frmDisbFind.Caption = "Add Transactions to [Batch " & cmb.ItemData(cmb.ListIndex) & "]"
                frmDisbFind.Show vbModal
            ElseIf Me.Tag = "ARP" Then
                LoadVBForm frmARFind
                frmARFind.Tag = cmb.ItemData(cmb.ListIndex)
                frmARFind.Caption = "Add Transactions to [Batch " & cmb.ItemData(cmb.ListIndex) & "]"
                Call ChooseText_wDash(frmARFind.cmbCurr, grdAll.TextMatrix(1, 4))
                frmARFind.Show vbModal
            End If
        End If
        
    Case 1: 'delete
        If grdAll.RowData(grdAll.row) > 0 Then
            If cmb.ListIndex >= 0 Then
                sTrans = ""
                For i = grdAll.row To grdAll.rowsel
                    If sTrans = "" Then
                        sTrans = "(" & grdAll.RowData(i)
                    Else
                        sTrans = sTrans & "," & grdAll.RowData(i)
                    End If
                Next i
                If sTrans <> "" Then
                    sTrans = sTrans & ")"
                End If
                If Me.Tag = "CHQ" Or Me.Tag = "EFT" Or Me.Tag = "DSB" Then
                    If MsgBox("Are you sure you want to DELETE this transaction(s) from Batch # " & cmb.ItemData(cmb.ListIndex), vbYesNo, GetAppTitle) = vbNo Then Exit Sub
                    txtSQL$ = "DELETE FROM disbursement WHERE batch_no = " & cmb.ItemData(cmb.ListIndex) & " AND transaction_number IN " & sTrans
                ElseIf Me.Tag = "ARP" Then
                    If MsgBox("Are you sure you want to DELETE this reservation(s) from Batch # " & cmb.ItemData(cmb.ListIndex), vbYesNo, GetAppTitle) = vbNo Then Exit Sub
                    txtSQL$ = "DELETE FROM receivable WHERE batch_no = " & cmb.ItemData(cmb.ListIndex) & " AND trip_id IN " & sTrans
                End If
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    Exit Sub
                End If
            End If
            Call CLEARGrid(grdAll, "")
        End If
        
    End Select
    
'    If Me.Tag = "CHQ" Then
'        txtSQL$ = "SELECT DISTINCT batch_no, CONVERT(varchar, batch_no) + ' - ' + creator_id FROM disbursement WHERE company_code = " & gCoID & " AND office_id = " & gOffID & " AND batch_type = 'CHQ' ORDER BY batch_no"
'    ElseIf Me.Tag = "EFT" Then
'        txtSQL$ = "SELECT DISTINCT batch_no, CONVERT(varchar, batch_no) + ' - ' + creator_id FROM disbursement WHERE company_code = " & gCoID & " AND office_id = " & gOffID & " AND batch_type = 'EFT' ORDER BY batch_no"
    If Me.Tag = "DSB" Then
        txtSQL$ = "SELECT DISTINCT batch_no, CONVERT(varchar, batch_no) + ' - ' + creator_id FROM disbursement WHERE company_code = " & gCoID & " AND office_id = " & gOffID & " ORDER BY batch_no DESC"
    ElseIf Me.Tag = "ARP" Then
        txtSQL$ = "SELECT DISTINCT batch_no, CONVERT(varchar, batch_no) + ' - ' + user_id FROM receivable WHERE company_code = " & gCoID & " AND office_id = " & gOffID & " ORDER BY batch_no DESC"
    End If
    Call LoadBox(cmb, txtSQL, 0)
    
End Sub


Private Sub prntmnu_Click(Index As Integer)
Dim frmTxt As String
Dim frmGrpTxt$
Dim sort() As String
Dim rptName As String
Dim rptTitle As String
Dim param() As String
Dim subfrmTxt() As String

    ReDim param(0)
    ReDim sort(0)
    ReDim subfrmTxt(0)
    frmGrpTxt = ""

    Select Case Index
    Case 0: 'All
        If Me.Tag = "CHQ" Or Me.Tag = "EFT" Or Me.Tag = "DSB" Then
            rptName = gRPTDIR & "disburse.rpt"
        End If
    Case 1:     'Batch
        If cmb.ListIndex <= 0 Then
            Exit Sub
        End If
        If Me.Tag = "CHQ" Or Me.Tag = "EFT" Or Me.Tag = "DSB" Then
            rptName = gRPTDIR & "disburse.rpt"
        End If
        frmTxt = "{disbursement.batch_no} = " & cmb.ItemData(cmb.ListIndex)
    End Select
    
    rptTitle = "Disbursements Selected for Payment"
    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    
End Sub
