VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmAddLay2 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Select Contract"
   ClientHeight    =   8580
   ClientLeft      =   1770
   ClientTop       =   825
   ClientWidth     =   10560
   Icon            =   "frmAddLay2.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8580
   ScaleWidth      =   10560
   ShowInTaskbar   =   0   'False
   Begin MSFlexGridLib.MSFlexGrid grdCnt 
      Height          =   5415
      Left            =   120
      TabIndex        =   7
      Top             =   1920
      Width           =   10215
      _ExtentX        =   18018
      _ExtentY        =   9551
      _Version        =   393216
      SelectionMode   =   1
      AllowUserResizing=   3
   End
   Begin VB.Frame Frame1 
      Caption         =   "Search Criteria"
      Height          =   1455
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   8775
      Begin VB.TextBox txtCon 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   1560
         TabIndex        =   13
         Top             =   280
         Width           =   945
      End
      Begin VB.ComboBox cmbType 
         Height          =   315
         Left            =   1560
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   1000
         Width           =   4095
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   1560
         TabIndex        =   2
         Top             =   640
         Width           =   5625
      End
      Begin VB.CommandButton btnAdm 
         Caption         =   "Search"
         Height          =   375
         Index           =   0
         Left            =   7440
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   960
         Width           =   1215
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Contract #:"
         Height          =   255
         Index           =   4
         Left            =   120
         TabIndex        =   12
         Top             =   280
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Contract &Type:"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   3
         Top             =   1000
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Contract Name:"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   1
         Top             =   640
         Width           =   1335
      End
   End
   Begin VB.CommandButton btnAdm 
      Caption         =   "Cancel"
      Height          =   375
      Index           =   4
      Left            =   9240
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   8040
      Width           =   1095
   End
   Begin VB.CommandButton btnAdm 
      Caption         =   "&OK"
      Height          =   375
      Index           =   2
      Left            =   7920
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   8040
      Width           =   1095
   End
   Begin VB.ListBox lstSup 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00000000&
      Height          =   645
      Left            =   120
      TabIndex        =   9
      Top             =   7800
      Width           =   7575
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   10920
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Label lbl 
      Caption         =   "&Available Suppliers:"
      Height          =   255
      Index           =   3
      Left            =   120
      TabIndex        =   8
      Top             =   7440
      Width           =   1815
   End
   Begin VB.Label lbl 
      Caption         =   "&List of Contracts:"
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   6
      Top             =   1680
      Width           =   1815
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   0
      X2              =   10800
      Y1              =   15
      Y2              =   0
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "S&earch for Contract"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Save"
         Index           =   2
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Cancel"
         Index           =   4
      End
   End
End
Attribute VB_Name = "frmAddLay2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnAdm_Click(Index As Integer)
    Call flemnu_Click(Index)
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$

    Select Case Index
    Case 0:     'Search
        
        lstSup.clear
        
        If Len(Trim$(txtCon.Text)) <= 0 Then
            txtCon.Text = 0
        End If
        txtItem.Text = Trim$(txtItem.Text)
        If Len(txtItem.Text) < 1 And Val(txtCon.Text) < 1 Then Exit Sub
               
        If Val(Trim$(txtCon.Text)) > 0 Then
            txtSQL$ = "SELECT contract_id AS id, contract_id, description, CONVERT(varchar(12), start_date, 106) as start_date, CONVERT(varchar(12), end_date, 106) as end_date, status_text FROM dbo.contract_view (nolock) WHERE contract_id = " & Trim$(txtCon.Text)
        Else
            txtSQL$ = "SELECT contract_id AS id, contract_id, description, CONVERT(varchar(12), start_date, 106) as start_date, CONVERT(varchar(12), end_date, 106) as end_date, status_text FROM dbo.contract_view (nolock) WHERE supplier_code = " & cmbType.ItemData(cmbType.ListIndex) & " AND description LIKE '%" & FixQuote(txtItem.Text) & "%'"
        End If
        If Me.Tag = "1" Then  'pgh mod739 - Don't show closed contracts.
            txtSQL$ = txtSQL$ & " AND status1 <> 'C'"
        End If
        txtSQL$ = txtSQL$ & " ORDER BY description"
        Call LoadGrid(grdCnt, txtSQL$, "ID #" & vbTab & "Contract Name" & vbTab & "Start Date" & vbTab & "End Date" & vbTab & "Status")
        grdCnt.row = 1
        Call grdCnt_Click
    
    Case 2:     'Save
        If Len(Trim$(txtCon.Text)) <= 0 Then
            txtCon.Text = "0"
        End If
        txtItem.Text = Trim$(txtItem.Text)
               
        If Val(txtCon.Text) = 0 And Trim(txtItem.Text) = "" Then
            txtSQL$ = "SELECT 0 AS id, 0, '', '' as start_date, '' as end_date, ''"
            Call LoadGrid(grdCnt, txtSQL$, "ID #" & vbTab & "Contract Name" & vbTab & "Start Date" & vbTab & "End Date" & vbTab & "Status")
            grdCnt.row = 1
            
            txtSQL$ = "SELECT 0 as supplier_id, ''"
            Call LoadBox(lstSup, txtSQL$, 0)
            
        Else
            If grdCnt.RowData(grdCnt.row) < 0 Then
                Call MsgBox("You must select a Contract to Continue.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            
            If lstSup.ListIndex < 0 Then
                Call MsgBox("You must select a Supplier from this Contract.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        End If
        gCHANGEITEM = True
        Me.Hide
    Case 4:     'Cancel
        gCHANGEITEM = False
        Unload Me
    End Select
    
End Sub
Private Sub Form_Load()
Dim txtSQL$
   
    grdCnt.Cols = 6
    grdCnt.ColWidth(0) = 0
    grdCnt.ColWidth(2) = 4500
    grdCnt.ColWidth(3) = 1200
    grdCnt.ColWidth(4) = 1200
    grdCnt.ColWidth(5) = 2000
    
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE lookup.type = 'CONTRACT TYPE' AND id NOT IN (0, 3, 6, 9, 11) ORDER BY description"
    Call LoadBox(cmbType, txtSQL$, 0)
    
End Sub
Private Sub grdCnt_Click()
Dim txtSQL$
    If cmbType.ItemData(cmbType.ListIndex) = 9 Then
        txtSQL$ = "SELECT DISTINCT con_air.supplier_id, name + ', ' + airline_code FROM dbo.con_air (nolock), dbo.supplier (nolock), dbo.supplier_air (nolock) WHERE con_air.supplier_id = supplier.supplier_id AND supplier.supplier_id = supplier_air.supplier_id AND contract_id = " & grdCnt.RowData(grdCnt.row)
    Else
        txtSQL$ = "SELECT DISTINCT supplier_id, name + ',  ' + city_name FROM dbo.contract_city_view (nolock) WHERE contract_id = " & grdCnt.RowData(grdCnt.row)
    End If
    Call LoadBox(lstSup, txtSQL$, 0)
End Sub
Private Sub lstSup_Click()
Dim txtSQL$
    txtSQL$ = "SELECT city_id FROM dbo.supplier (nolock) WHERE supplier_id = " & lstSup.ItemData(lstSup.ListIndex)
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        lbl(3).Tag = RECSET(0)("city_id")
    End If
End Sub
Private Sub txtItem_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        btnAdm_Click (0)
    End If
End Sub
