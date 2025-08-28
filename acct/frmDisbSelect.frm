VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmDisbSel 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Batches"
   ClientHeight    =   5475
   ClientLeft      =   1035
   ClientTop       =   1815
   ClientWidth     =   8760
   ForeColor       =   &H80000008&
   Icon            =   "frmDisbSelect.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   5475
   ScaleWidth      =   8760
   ShowInTaskbar   =   0   'False
   Begin MSFlexGridLib.MSFlexGrid grdAll 
      Height          =   3495
      Left            =   120
      TabIndex        =   7
      Top             =   1320
      Width           =   8535
      _ExtentX        =   15055
      _ExtentY        =   6165
      _Version        =   393216
      Cols            =   7
      SelectionMode   =   1
      AllowUserResizing=   3
   End
   Begin VB.CommandButton btn 
      Caption         =   "&Close"
      Height          =   375
      Index           =   5
      Left            =   7320
      TabIndex        =   6
      Top             =   240
      Width           =   1335
   End
   Begin VB.CommandButton btn 
      Caption         =   "Delete &Batch"
      Height          =   375
      Index           =   1
      Left            =   5640
      TabIndex        =   3
      Top             =   720
      Width           =   1215
   End
   Begin VB.CommandButton btn 
      Caption         =   "&New Batch"
      Height          =   375
      Index           =   0
      Left            =   5640
      TabIndex        =   2
      Top             =   240
      Width           =   1215
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Add"
      Height          =   375
      Index           =   0
      Left            =   600
      TabIndex        =   4
      Top             =   4920
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Delete From Batch"
      Height          =   375
      Index           =   1
      Left            =   3360
      TabIndex        =   5
      Top             =   4920
      Width           =   1455
   End
   Begin VB.ComboBox cmb 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   960
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Tag             =   "city_id"
      Top             =   240
      Width           =   3975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Batch #:"
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   735
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   8760
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   0
      X2              =   8760
      Y1              =   15
      Y2              =   15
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
         Index           =   3
         Begin VB.Menu prntmnu 
            Caption         =   "&All"
            Index           =   0
         End
         Begin VB.Menu prntmnu 
            Caption         =   "&Batch"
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
   Begin VB.Menu mnu 
      Caption         =   "&Help"
      Index           =   2
      Begin VB.Menu hlpmnu 
         Caption         =   "&Contents"
         Index           =   0
      End
      Begin VB.Menu hlpmnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu hlpmnu 
         Caption         =   "&About ..."
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmDisbSel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.
Private comp As Integer
Private Loading As Integer
Private Sub btn_Click(Index As Integer)

    flemnu_Click (Index)
    
End Sub


Private Sub btnsel_Click(Index As Integer)

    optmnu_Click (Index)
    
End Sub

Private Sub cmb_Click()
Dim txtSQL$
    If Me.Tag = "CHQ" Or Me.Tag = "EFT" Then
        txtSQL$ = "SELECT transaction_number, transaction_number as trans, LTRIM(RTRIM(name)), net, currency_code, LTRIM(RTRIM(description)), journal_code, journal_type FROM disbursement WHERE batch_no = " & cmb.ItemData(cmb.ListIndex)
        Call LoadGrid(grdAll, txtSQL, "Trans #" & vbTab & "Reference" & vbTab & "Net" & vbTab & "Currency" & vbTab & "Description" & vbTab & "Journal" & vbTab & "Journal Type")
    ElseIf Me.Tag = "ARP" Then
        txtSQL$ = "SELECT trip_id, trip_id as trip, LTRIM(RTRIM(name)), amt, currency_code FROM receivable WHERE batch_no = " & cmb.ItemData(cmb.ListIndex)
        Call LoadGrid(grdAll, txtSQL, "Res#" & vbTab & "Customer" & vbTab & "Amt" & vbTab & "Currency")
    End If
   
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$

    Select Case Index
    Case 0:  'new
        If Me.Tag = "CHQ" Then
            Load frmDisbFind
            frmDisbFind.Tag = 0
            frmDisbFind.lblBatchType = "CHQ"
            frmDisbFind.Show vbModal
        ElseIf Me.Tag = "EFT" Then
            Load frmDisbFind
            frmDisbFind.Tag = 0
            frmDisbFind.lblBatchType = "EFT"
            frmDisbFind.Show vbModal
        ElseIf Me.Tag = "ARP" Then
            Load frmARFind
            frmARFind.Tag = 0
            frmDisbFind.lblBatchType = "ARP"
            frmARFind.Show vbModal
        End If
     
    Case 1:     'Delete Batch
        If cmb.ListCount <= 0 Then Exit Sub
        If MsgBox("Are you sure you want to DELETE Batch # " & cmb.ItemData(cmb.ListIndex) & "?", vbYesNo, "Confirm") = vbNo Then
            Exit Sub
        End If
        If Me.Tag = "CHQ" Or Me.Tag = "EFT" Then
            txtSQL$ = "DELETE FROM disbursement WHERE batch_no = " & cmb.ItemData(cmb.ListIndex)
        ElseIf Me.Tag = "ARP" Then
            txtSQL$ = "DELETE FROM receivable WHERE batch_no = " & cmb.ItemData(cmb.ListIndex)
        End If
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            Call MsgBox("Batch cannot be deleted!", vbOKOnly, "Error")
            Exit Sub
        End If
        cmb.RemoveItem (cmb.ListIndex)
        If cmb.ListCount > 0 Then
            cmb.ListIndex = 0
        Else
            grdAll.clear
        End If
        
    Case 2:   'dash
        
    Case 3:     'Print
    
    Case 4:     'Dash
    
    Case 5:   'cancel
        Unload Me
    End Select
    Screen.MousePointer = vbDefault

End Sub

Private Sub Form_Activate()
Dim txtSQL$
    
    Loading = False
    Select Case Me.Tag
    Case "CHQ":     'Cheque Batches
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
        txtSQL$ = "SELECT DISTINCT batch_no, CONVERT(varchar, batch_no) + ' - ' + user_id FROM disbursement WHERE company_code = " & gCoID & " AND office_id = " & gOffID & " AND batch_type = 'CHQ' ORDER BY batch_no"
    
    Case "EFT":     'EFT Batches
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
        txtSQL$ = "SELECT DISTINCT batch_no, CONVERT(varchar, batch_no) + ' - ' + user_id FROM disbursement WHERE company_code = " & gCoID & " AND office_id = " & gOffID & " AND batch_type = 'EFT' ORDER BY batch_no"
    
    Case "ARP":     'A/R Batches
        With grdAll
            .Cols = 5
            .ColWidth(0) = 0
            .ColWidth(1) = 700
            .ColWidth(2) = 2400
            .ColWidth(3) = 925
            .ColWidth(4) = 900
        End With
        txtSQL$ = "SELECT DISTINCT batch_no, CONVERT(varchar, batch_no) + ' - ' + user_id FROM receivable WHERE company_code = " & gCoID & " AND office_id = " & gOffID & " ORDER BY batch_no" 'RJC Mod #9
        'disable print menu options when this screen is called from Accounts Receivables
        flemnu(3).Enabled = False
        prntmnu(0).Enabled = False
        prntmnu(1).Enabled = False
    
    End Select
    
    'Load batch combo box
    Call LoadBox(cmb, txtSQL, 0)
    
    Screen.MousePointer = vbDefault

End Sub

Private Sub Form_Load()

    Screen.MousePointer = vbHourglass
    
    Loading = True
    
    Call PlaceForm(Me)
    
End Sub


Private Sub hlpmnu_Click(Index As Integer)

    Call ShowHELP(Index)

End Sub

Private Sub optmnu_Click(Index As Integer)
Dim txtSQL$
    
    Select Case Index
    Case 0:     'Add
        If cmb.ListIndex > -1 Then
            gMODIFY = True
            
            If Me.Tag = "CHQ" Then 'RJC Mod #9
                Load frmDisbFind
                frmDisbFind.Tag = cmb.ItemData(cmb.ListIndex)
                frmDisbFind.lblBatchType = "CHQ"
                frmDisbFind.Caption = "Add Transactions to [Batch " & cmb.ItemData(cmb.ListIndex) & "]"
                frmDisbFind.Show vbModal
            ElseIf Me.Tag = "EFT" Then 'RJC Mod #9
                Load frmDisbFind
                frmDisbFind.Tag = cmb.ItemData(cmb.ListIndex)
                frmDisbFind.lblBatchType = "EFT"
                frmDisbFind.Caption = "Add Transactions to [Batch " & cmb.ItemData(cmb.ListIndex) & "]"
                frmDisbFind.Show vbModal
            ElseIf Me.Tag = "ARP" Then 'RJC Mod #9
                Load frmARFind
                frmARFind.Tag = cmb.ItemData(cmb.ListIndex)
                frmDisbFind.lblBatchType = "ARP"
                frmARFind.Caption = "Add Transactions to [Batch " & cmb.ItemData(cmb.ListIndex) & "]"
                frmARFind.Show vbModal
            End If
        End If
        
    Case 1: 'delete
        If grdAll.RowData(grdAll.Row) > 0 Then
            If cmb.ListIndex >= 0 Then
                If Me.Tag = "CHQ" Or Me.Tag = "EFT" Then
                    If MsgBox("Are you sure you want to DELETE this transaction from Batch # " & cmb.ItemData(cmb.ListIndex), vbYesNo, "Confirm") = vbNo Then Exit Sub
                    txtSQL$ = "DELETE FROM disbursement WHERE batch_no = " & cmb.ItemData(cmb.ListIndex) & " AND transaction_number = " & grdAll.RowData(grdAll.Row)
                ElseIf Me.Tag = "ARP" Then
                    If MsgBox("Are you sure you want to DELETE this booking from Batch # " & cmb.ItemData(cmb.ListIndex), vbYesNo, "Confirm") = vbNo Then Exit Sub
                    txtSQL$ = "DELETE FROM receivable WHERE batch_no = " & cmb.ItemData(cmb.ListIndex) & " AND trip_id = " & grdAll.RowData(grdAll.Row)
                End If
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    Exit Sub
                End If
            End If
            Call CLEARGrid(grdAll, "")
        End If
        
    End Select
    
    If Me.Tag = "CHQ" Then
        txtSQL$ = "SELECT DISTINCT batch_no, CONVERT(varchar, batch_no) + ' - ' + user_id FROM disbursement WHERE company_code = " & gCoID & " AND office_id = " & gOffID & " AND batch_type = 'CHQ' ORDER BY batch_no"
    ElseIf Me.Tag = "EFT" Then
        txtSQL$ = "SELECT DISTINCT batch_no, CONVERT(varchar, batch_no) + ' - ' + user_id FROM disbursement WHERE company_code = " & gCoID & " AND office_id = " & gOffID & " AND batch_type = 'EFT' ORDER BY batch_no"
    ElseIf Me.Tag = "ARP" Then
        txtSQL$ = "SELECT DISTINCT batch_no, CONVERT(varchar, batch_no) + ' - ' + user_id FROM receivable WHERE company_code = " & gCoID & " AND office_id = " & gOffID & " ORDER BY batch_no" 'RJC Mod #9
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

    Screen.MousePointer = vbHourglass
    Select Case Index
    Case 0: 'All
        If Me.Tag = "CHQ" Or Me.Tag = "EFT" Then
            rptName = GetAppName & gRPTDIR & "disburse.rpt"
        End If
    Case 1:     'Batch
        If cmb.ListIndex <= 0 Then
            Screen.MousePointer = vbDefault
            Exit Sub
        End If
        If Me.Tag = "CHQ" Or Me.Tag = "EFT" Then
            rptName = GetAppName & gRPTDIR & "disburse.rpt"
        End If
        frmTxt = "{disbursement.batch_no} = " & cmb.ItemData(cmb.ListIndex)
    End Select
    
    rptTitle = "Disbursements Selected for Payment"
    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    
    Screen.MousePointer = vbDefault
    
End Sub
