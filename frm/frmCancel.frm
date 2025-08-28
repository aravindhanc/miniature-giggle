VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmCancel 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cancellation/Deposit/Final Pay Rules"
   ClientHeight    =   5565
   ClientLeft      =   150
   ClientTop       =   720
   ClientWidth     =   11220
   Icon            =   "frmCancel.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5565
   ScaleWidth      =   11220
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnSel 
      Caption         =   "&Close"
      Height          =   375
      Left            =   9840
      TabIndex        =   4
      Top             =   5040
      Width           =   1215
   End
   Begin VB.CommandButton btnOpt 
      Caption         =   "&Modify ..."
      Height          =   375
      Index           =   2
      Left            =   3360
      TabIndex        =   3
      Top             =   5040
      Width           =   975
   End
   Begin VB.CommandButton btnOpt 
      Caption         =   "&Delete"
      Height          =   375
      Index           =   1
      Left            =   1800
      TabIndex        =   2
      Top             =   5040
      Width           =   975
   End
   Begin VB.CommandButton btnOpt 
      Caption         =   "&Add ..."
      Height          =   375
      Index           =   0
      Left            =   240
      TabIndex        =   1
      Top             =   5040
      Width           =   975
   End
   Begin MSFlexGridLib.MSFlexGrid grdCancel 
      Height          =   4455
      Left            =   120
      TabIndex        =   0
      Top             =   480
      Width           =   10935
      _ExtentX        =   19288
      _ExtentY        =   7858
      _Version        =   393216
      SelectionMode   =   1
      AllowUserResizing=   1
   End
   Begin VB.Label Label1 
      Caption         =   "List of Rules:"
      Height          =   255
      Left            =   240
      TabIndex        =   5
      Top             =   240
      Width           =   1095
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   11040
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   120
      X2              =   11040
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   0
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu optmnu 
         Caption         =   "&Add ..."
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Delete"
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Modify ..."
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmCancel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading             As Boolean
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean

Private Sub btnopt_Click(Index As Integer)
    Call optmnu_Click(Index)
End Sub
Private Sub btnsel_Click()
    Call flemnu_Click(0)
End Sub
Private Sub flemnu_Click(Index As Integer)
    Unload Me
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
    Call loadgrdCancel
    Loading = True
End Sub
Private Sub grdCancel_DblClick()
    If prvModify Then Call optmnu_Click(2)
End Sub
Private Sub loadgrdCancel()
    Dim txtSQL$
    'Set grdCancel widths and column names
    grdCancel.Cols = 25
    grdCancel.ColWidth(0) = 200     'Nothing
    grdCancel.ColWidth(1) = 0       'Company Code(Hidden)
    grdCancel.ColWidth(2) = 1500    'Company Name
    grdCancel.ColWidth(3) = 900    'Application
    grdCancel.ColWidth(4) = 0       'Brand ID(Hidden)
    grdCancel.ColWidth(5) = 1500    'Brand Description
    grdCancel.ColWidth(6) = 0       'Package Type ID(Hidden)
    grdCancel.ColWidth(7) = 1500    'Package Type Description
    grdCancel.ColWidth(8) = 0       'Tour Market ID(Hidden)
    grdCancel.ColWidth(9) = 1500    'Tour Maket Description
    grdCancel.ColWidth(10) = 0       'Tour Classification ID(Hidden)
    grdCancel.ColWidth(11) = 1500    'Tour Classification Description
    grdCancel.ColWidth(12) = 0       'Package ID(Hidden)
    grdCancel.ColWidth(13) = 1500   'Package Name
    grdCancel.ColWidth(14) = 0      'Contract Type ID(Hidden)
    grdCancel.ColWidth(15) = 1500   'Contract Type Description
    grdCancel.ColWidth(16) = 0      'Contract ID(Hidden)
    grdCancel.ColWidth(17) = 1500   'Contract Name
    grdCancel.ColWidth(18) = 500    'From (days min)
    grdCancel.ColWidth(19) = 500    'To (days max)
    grdCancel.ColWidth(20) = 0      'Action Code(Hidden)
    grdCancel.ColWidth(21) = 1500   'Action Description
    grdCancel.ColWidth(22) = 700    'Amount/Rate
    grdCancel.ColAlignment(22) = 7  'Right align column - rate
    grdCancel.ColWidth(23) = 0      'Item Type Code(Hidden)
    grdCancel.ColWidth(24) = 900    'Item Type Description
    grdCancel.Row = 1
    grdCancel.col = 1
                   
    txtSQL$ = "SELECT 0, company_code, company_name, application, brand_id, brand_description, pckg_type, package_type_description, tour_market_id, tour_market_description, tour_classification_id, tour_classification_description, package_id, package_name, contract_type_id, contract_type_description, contract_id, contract_name, days_min, days_max, action, action_description, rate, item_type, item_type_description FROM trip_cancel_view_new ORDER BY company_code, application"
    Call CLEARGrid(grdCancel, "Comp#" & vbTab & "Company" & vbTab & "Application" & vbTab & "Brand#" & vbTab & "Brand" & vbTab & "PckgType#" & vbTab & "Package Type" & vbTab & "Mkt#" & vbTab & "Tour Market" & vbTab & "Class#" & vbTab & "Tour Classification" & vbTab & "Pckg#" & vbTab & "Package" & vbTab & "CntType#" & vbTab & "Contract Type" & vbTab & "Cont#" & vbTab & "Contract" & vbTab & "From" & vbTab & "To" & vbTab & "Actn" & vbTab & "Action" & vbTab & "Amt/Rate" & vbTab & "ITyp" & vbTab & "Type")
    Call LoadGrid(grdCancel, txtSQL$, "Comp#" & vbTab & "Company" & vbTab & "Application" & vbTab & "Brand#" & vbTab & "Brand" & vbTab & "PckgType#" & vbTab & "Package Type" & vbTab & "Mkt#" & vbTab & "Tour Market" & vbTab & "Class#" & vbTab & "Tour Classification" & vbTab & "Pckg#" & vbTab & "Package" & vbTab & "CntType#" & vbTab & "Contract Type" & vbTab & "Cont#" & vbTab & "Contract" & vbTab & "From" & vbTab & "To" & vbTab & "Actn" & vbTab & "Action" & vbTab & "Amt/Rate" & vbTab & "ITyp" & vbTab & "Type")
    
End Sub
Private Sub optmnu_Click(Index As Integer)
Dim txtSQL$
    
    Select Case Index
    Case 0:     'Add
        LoadVBForm frmAddCancel
        frmAddCancel.Caption = "Add " & frmAddCancel.Caption
        frmAddCancel.Show vbModal
        If gCHANGE Then
            Call loadgrdCancel
        End If

    Case 1:     'Delete
        If MsgBox("Are you sure you want to DELETE this rule?", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If

        txtSQL$ = "DELETE FROM trip_cancel_new WHERE company_code = " & grdCancel.TextMatrix(grdCancel.Row, 1) & " AND application = '" & grdCancel.TextMatrix(grdCancel.Row, 3) & "' AND brand_id = " & grdCancel.TextMatrix(grdCancel.Row, 4) & " AND pckg_type = " & grdCancel.TextMatrix(grdCancel.Row, 6) & " AND tour_market_id = " & grdCancel.TextMatrix(grdCancel.Row, 8) & " AND tour_classification_id = " & grdCancel.TextMatrix(grdCancel.Row, 10) & " AND package_id = " & grdCancel.TextMatrix(grdCancel.Row, 12) & " AND contract_type_id = " & grdCancel.TextMatrix(grdCancel.Row, 14) & " AND contract_id = " & grdCancel.TextMatrix(grdCancel.Row, 16) & " AND days_min = " & grdCancel.TextMatrix(grdCancel.Row, 18) & " AND days_max = " & grdCancel.TextMatrix(grdCancel.Row, 19) & " AND action = " & grdCancel.TextMatrix(grdCancel.Row, 20) & " AND item_type = '" & grdCancel.TextMatrix(grdCancel.Row, 23) & "'"
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) <= 0 Then Exit Sub
        Call loadgrdCancel
        
    Case 2:     'Modify
    
        LoadVBForm frmAddCancel
        gMODIFY = True
        frmAddCancel.Caption = "Modify " & frmAddCancel.Caption
        Select Case grdCancel.TextMatrix(grdCancel.Row, 3)
        Case "CLX":
            frmAddCancel.lbl(0).Tag = 1
        Case "DEP":
            frmAddCancel.lbl(0).Tag = 2
        Case "FIN":
            frmAddCancel.lbl(0).Tag = 3
        End Select
        'Store current values into the TAG property of each relevant label
        frmAddCancel.lbl(1).Tag = grdCancel.TextMatrix(grdCancel.Row, 1)     'Company Code
        frmAddCancel.lbl(2).Tag = grdCancel.TextMatrix(grdCancel.Row, 4)     'Brand ID
        frmAddCancel.lbl(3).Tag = grdCancel.TextMatrix(grdCancel.Row, 6)     'Package Type ID
        frmAddCancel.lbl(4).Tag = grdCancel.TextMatrix(grdCancel.Row, 8)     'Tour Market ID
        frmAddCancel.lbl(5).Tag = grdCancel.TextMatrix(grdCancel.Row, 10)    'Tour Classification ID
        frmAddCancel.lblPackage.Tag = grdCancel.TextMatrix(grdCancel.Row, 12)     'Package#
        frmAddCancel.lblPackage.Caption = grdCancel.TextMatrix(grdCancel.Row, 13)     'Package Name
        frmAddCancel.lbl(7).Tag = grdCancel.TextMatrix(grdCancel.Row, 14)     'Contract Type ID
        frmAddCancel.lblContract.Tag = grdCancel.TextMatrix(grdCancel.Row, 16)     'Contract#
        frmAddCancel.lblContract.Caption = grdCancel.TextMatrix(grdCancel.Row, 17)     'Contract Name
        frmAddCancel.lbl(9).Tag = grdCancel.TextMatrix(grdCancel.Row, 18)    'Days Min
        frmAddCancel.lbl(10).Tag = grdCancel.TextMatrix(grdCancel.Row, 19)    'Days Max
        frmAddCancel.lbl(11).Tag = grdCancel.TextMatrix(grdCancel.Row, 20)    'Action Code
        frmAddCancel.lbl(12).Tag = grdCancel.TextMatrix(grdCancel.Row, 22)    'Amount/Rate
        frmAddCancel.lbl(13).Tag = grdCancel.TextMatrix(grdCancel.Row, 23)  'Item Type Code
        frmAddCancel.Show vbModal
        gMODIFY = False
        If gCHANGE Then
            Call loadgrdCancel
        End If
        
    End Select
    gCHANGE = False
End Sub

