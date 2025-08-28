VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmBrochure 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Brochure Requests"
   ClientHeight    =   4230
   ClientLeft      =   45
   ClientTop       =   615
   ClientWidth     =   8790
   Icon            =   "frmBrochure.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4230
   ScaleWidth      =   8790
   ShowInTaskbar   =   0   'False
   Begin VB.ComboBox cmbBro 
      Height          =   315
      Left            =   3360
      Style           =   2  'Dropdown List
      TabIndex        =   10
      Top             =   360
      Width           =   3015
   End
   Begin VB.ComboBox cmbComp 
      Height          =   315
      Left            =   120
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   360
      Width           =   3015
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Modify ..."
      Height          =   375
      Index           =   2
      Left            =   5213
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   3720
      Width           =   975
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Delete"
      Height          =   375
      Index           =   1
      Left            =   3908
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   3720
      Width           =   975
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Add ..."
      Height          =   375
      Index           =   0
      Left            =   2603
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   3720
      Width           =   975
   End
   Begin MSFlexGridLib.MSFlexGrid grdCust 
      Height          =   2535
      Left            =   120
      TabIndex        =   3
      Top             =   1080
      Width           =   8535
      _ExtentX        =   15055
      _ExtentY        =   4471
      _Version        =   393216
      SelectionMode   =   1
      AllowUserResizing=   3
   End
   Begin VB.CommandButton btnAdm 
      Caption         =   "Close"
      Height          =   375
      Left            =   7200
      TabIndex        =   7
      Top             =   240
      Width           =   1335
   End
   Begin VB.Label lbl 
      Caption         =   "Brochure Codes:"
      Height          =   255
      Index           =   1
      Left            =   3360
      TabIndex        =   11
      Top             =   120
      Width           =   2535
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Total Requests:"
      Height          =   255
      Index           =   4
      Left            =   6240
      TabIndex        =   9
      Top             =   840
      Width           =   1335
   End
   Begin VB.Label lblReq 
      Alignment       =   1  'Right Justify
      Caption         =   "0"
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   7560
      TabIndex        =   8
      Top             =   840
      Width           =   855
   End
   Begin VB.Label lbl 
      Caption         =   "Select a &Company:"
      Height          =   255
      Index           =   3
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   2535
   End
   Begin VB.Label lbl 
      Caption         =   "&List of Requests:"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   2
      Top             =   840
      Width           =   1335
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "Print &Preview"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "Print Request &Labels"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Clear Requests"
         Index           =   3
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
         Caption         =   "&Add Request"
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Delete Request"
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Modify Request"
         Index           =   2
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Refresh"
         Index           =   4
         Shortcut        =   {F5}
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Brochures"
      Index           =   2
      Begin VB.Menu bromnu 
         Caption         =   "&Add Brochure Code ..."
         Index           =   0
      End
      Begin VB.Menu bromnu 
         Caption         =   "&Delete Brochure Code"
         Index           =   1
      End
      Begin VB.Menu bromnu 
         Caption         =   "&Modify Brochure Code ..."
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Help"
      Index           =   3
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
Attribute VB_Name = "frmBrochure"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub bromnu_Click(Index As Integer)
Dim txtSQL$, bro$, desc$

    If cmbComp.ListIndex < 0 Then Exit Sub
    
    Select Case Index
    Case 0: 'Add
        bro$ = InputBox("Enter New Brochure Code:", "New Brochure", "")
        desc$ = InputBox("Enter a Description:", "New Brochure", "")
        If Len(bro$) > 0 And Len(desc$) > 0 Then
            txtSQL$ = "INSERT INTO brochure_request (request_id, company_code, brochure_id, request_desc) VALUES (0, " & cmbComp.ItemData(cmbComp.ListIndex) & ", '" & FixQuote(bro$) & "', '" & FixQuote(desc$) & "')"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) > -1 Then
                Call cmbComp_Click
            End If
        End If
        
    Case 1:     'Del
        If cmbBro.ListIndex <= 0 Then Exit Sub
        
        If MsgBox("Are you sure you want to DELETE " & cmbBro.List(cmbBro.ListIndex) & "?", vbYesNo, GetAppTitle) = vbYes Then
            txtSQL$ = "DELETE brochure_request WHERE request_id = 0 AND company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND brochure_id = '" & Trim$(Left$(cmbBro.Text, InStr(cmbBro.Text, "-") - 1)) & "'"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) > -1 Then
                Call cmbComp_Click
            End If
        End If
        
    Case 2: 'Mod
        If InStr(cmbBro.Text, "-") > 0 Then
            bro$ = Trim$(Left$(cmbBro.Text, InStr(cmbBro.Text, "-") - 1))
        Else
            bro$ = cmbBro.Text
        End If
        If InStr(cmbBro.Text, "-") > 0 Then
            desc$ = Trim$(Right$(cmbBro.Text, Len(cmbBro.Text) - InStr(cmbBro.Text, "-") - 1))
        Else
            desc$ = cmbBro.Text
        End If
        
        bro$ = InputBox("Enter Brochure Code:", "Edit Brochure", bro$)
        desc$ = InputBox("Enter a Description:", "New Brochure", desc$)
        If Len(bro$) > 0 And Len(desc$) > 0 Then
            txtSQL$ = "UPDATE brochure_request SET brochure_id = '" & FixQuote(bro$) & "', request_desc = '" & FixQuote(desc$) & "' WHERE request_id = 0 AND company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & "  AND brochure_id = '" & Trim$(Left$(cmbBro.Text, InStr(cmbBro.Text, "-") - 1)) & "'"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) > -1 Then
                Call cmbComp_Click
            End If
        End If
        
    End Select
    
End Sub

Private Sub btnAdm_Click()

    Call flemnu_Click(5)
    
End Sub

Private Sub btnsel_Click(Index As Integer)

    Call optmnu_Click(Index)
    
End Sub

Private Sub cmbComp_Click()
Dim txtSQL$

    txtSQL$ = "SELECT 0, brochure_id + ' - ' + request_desc FROM brochure_request WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND request_id = 0"
    Call LoadBox_wText(cmbBro, txtSQL$, 0, "ALL")
    
    loadRequests
    
End Sub

Private Sub cmbComp_DblClick()

    Call optmnu_Click(2)
    
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$
Dim i As Integer
Dim frmTxt$
Dim frmGrpTxt$
Dim sort() As String
Dim subfrmTxt() As String
Dim param() As String
Dim rptTitle As String
Dim rptName As String
    
frmTxt$ = ""
frmGrpTxt = ""
ReDim sort(0)
ReDim subfrmTxt(0)
ReDim param(0)

    Select Case Index
    Case 0:     'Print  Preview
        If cmbComp.ListIndex > -1 Then
            frmTxt = "{brochure_request_view.company_code} = " & cmbComp.ItemData(cmbComp.ListIndex) & ""
            rptTitle = "Brochure Request"
            rptName = gRPTDIR & "bro_request.rpt"
            Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
        End If
        
    Case 1:     'Print Labels
        If cmbComp.ListIndex > -1 Then
            frmTxt = "{brochure_request_view.company_code} = " & cmbComp.ItemData(cmbComp.ListIndex) & ""
            rptTitle = "Brochure Request"
            rptName = gRPTDIR & "bro_request.rpt"
            Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
        End If
    Case 2:     'Dash
            
    Case 3:     'Clear Requests
        If cmbComp.ListIndex > -1 Then
            gDB.BeginTrans
            SetMousePointer vb6Hourglass    'hourglass pointer
            For i = 1 To grdCust.Rows - 1
                txtSQL$ = "SELECT customer_id, customer_code FROM brochure_request WHERE request_id = " & grdCust.RowData(i)
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    If Not vb6IsNull(RECSET(0)("customer_code")) Then
                        If RECSET(0)("customer_code") = 1 Then    'Customer
                            txtSQL = "UPDATE customer SET bro_request_desc = CONVERT(varchar(24), GETDATE()) + ' ' + (SELECT DISTINCT request_desc FROM brochure_request WHERE request_id = " & grdCust.RowData(i) & ") WHERE customer_id = " & RECSET(0)("customer_id")
                        ElseIf RECSET(0)("customer_code") = 2 Then    'Pax Profile
                            txtSQL = "UPDATE pax_profile SET request_desc = CONVERT(varchar(24), GETDATE()) + ' ' + (SELECT DISTINCT request_desc FROM brochure_request WHERE request_id = " & grdCust.RowData(i) & ") WHERE profile_id = " & RECSET(0)("customer_id")
                        End If
                        If ATTEMPT(1, TRANSACTION, txtSQL, False) < 0 Then
                            gDB.RollbackTrans
                            Exit Sub
                        End If
                    End If
                End If
            Next i
        
            txtSQL = "DELETE FROM brochure_request WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND request_id > 0"
            If ATTEMPT(1, TRANSACTION, txtSQL, False) < 0 Then Exit Sub
            
            gDB.CommitTrans
            SetMousePointer vb6Default
            Call loadRequests
        End If
        
    Case 4:     'Dash
    
    Case 5:     'Close
        Unload Me
        
    End Select
    
End Sub

Private Sub Form_Load()
Dim txtSQL$
    grdCust.Cols = 11
    grdCust.TextMatrix(0, 1) = "Name"
    grdCust.TextMatrix(0, 2) = "IATA #"
    grdCust.TextMatrix(0, 3) = "Address"
    grdCust.TextMatrix(0, 4) = "City"
    grdCust.TextMatrix(0, 5) = "State"
    grdCust.TextMatrix(0, 6) = "Zip"
    grdCust.TextMatrix(0, 7) = "Country"
    grdCust.TextMatrix(0, 8) = "Attention"
    grdCust.TextMatrix(0, 9) = "Request"
    grdCust.TextMatrix(0, 10) = "Created By"
    
    grdCust.ColWidth(0) = 0
    grdCust.ColWidth(1) = 2000
    grdCust.ColWidth(3) = 2000
    grdCust.ColAlignment(3) = flexAlignLeftCenter
    grdCust.ColWidth(9) = 3000
    grdCust.ColWidth(10) = 1200
    grdCust.ColAlignment(10) = flexAlignLeftCenter
    
    txtSQL$ = "SELECT company_code, company_name FROM company ORDER BY company_code"
    Call LoadBox(cmbComp, txtSQL$, 0)
    If gCoID > 0 Then
        Call ChooseItem(cmbComp, gCoID)
    End If
    
    Call loadRequests
    
End Sub

Private Sub loadRequests()
Dim txtSQL$, reqstr$
Dim rcds&
Dim i As Integer
Dim j As Integer
Dim lastReq As Integer

    If cmbComp.ListIndex > -1 Then
        txtSQL$ = "SELECT DISTINCT request_id, name, IATA_Number, address_1 + ' ' + address_2, city, state, zip, country, attention, request_desc, creator_id FROM brochure_request WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND request_id > 0 ORDER BY request_id"
        rcds& = LoadGrid(grdCust, txtSQL$, "Name" & vbTab & "IATA #" & vbTab & "Address" & vbTab & "City" & vbTab & "State" & vbTab & "Zip" & vbTab & "Country" & vbTab & "Attention" & vbTab & "Request" & vbTab & "Created By")
        lblReq.Caption = rcds&
        grdCust.Row = 1
    End If
    
End Sub

Private Sub grdCust_DblClick()

    Call optmnu_Click(2)
    
End Sub


Private Sub optmnu_Click(Index As Integer)
Dim txtSQL$
Dim i As Integer

    Select Case Index
    Case 0: 'add
        gMODIFY = False
        
        LoadVBForm frmAddBrochure
        frmAddBrochure.Caption = "Add " & frmAddBrochure.Caption
        frmAddBrochure.Show vbModal
        If gCHANGE = True Then
            Call loadRequests
        End If
        
    Case 1: 'delete
        If grdCust.RowData(grdCust.Row) <= 0 Then Exit Sub
        
        For i = grdCust.Row To grdCust.rowsel
            txtSQL = "DELETE FROM brochure_request WHERE request_id = " & grdCust.RowData(i)
            If ATTEMPT(0, TRANSACTION, txtSQL, False) < 0 Then Exit Sub
        Next i
        Call loadRequests
        
    Case 2: ' modify
        If grdCust.RowData(grdCust.Row) <= 0 Then Exit Sub
        
        gMODIFY = True
        LoadVBForm frmAddBrochure
        frmAddBrochure.Caption = "Modify " & frmAddBrochure.Caption
        frmAddBrochure.Tag = grdCust.RowData(grdCust.Row)
        frmAddBrochure.Show vbModal
        If gCHANGE = True Then
            Call loadRequests
        End If
    
    Case 3:     'Dash
    
    Case 4:     'refresh
        Call loadRequests
        
    End Select
    
End Sub


