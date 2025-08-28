VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmAddContractPrice 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Contract Prices"
   ClientHeight    =   8340
   ClientLeft      =   750
   ClientTop       =   1590
   ClientWidth     =   13290
   ClipControls    =   0   'False
   ForeColor       =   &H80000008&
   Icon            =   "frmAddContractPrice.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   8340
   ScaleWidth      =   13290
   Tag             =   "Company"
   Begin VB.TextBox tagData 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   5520
      TabIndex        =   23
      Top             =   1680
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.ComboBox cmbSale 
      Height          =   315
      Left            =   7800
      Style           =   2  'Dropdown List
      TabIndex        =   21
      Top             =   840
      Width           =   3975
   End
   Begin VB.OptionButton optSort 
      Caption         =   "By Pax Type"
      Height          =   255
      Index           =   1
      Left            =   2520
      TabIndex        =   20
      Top             =   1680
      Width           =   1335
   End
   Begin VB.OptionButton optSort 
      Caption         =   "By Cost"
      Height          =   255
      Index           =   2
      Left            =   3840
      TabIndex        =   14
      Top             =   1680
      Width           =   1095
   End
   Begin VB.OptionButton optSort 
      Caption         =   "By Date"
      Height          =   255
      Index           =   0
      Left            =   1560
      TabIndex        =   13
      Top             =   1680
      Value           =   -1  'True
      Width           =   1095
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   0
      ScaleHeight     =   615
      ScaleWidth      =   13290
      TabIndex        =   19
      Top             =   7725
      Width           =   13290
      Begin VB.CommandButton btnsel 
         Caption         =   "Close"
         Height          =   375
         Index           =   2
         Left            =   11520
         Style           =   1  'Graphical
         TabIndex        =   17
         Top             =   120
         Width           =   1215
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "Save"
         Height          =   375
         Index           =   0
         Left            =   10080
         Style           =   1  'Graphical
         TabIndex        =   16
         Top             =   120
         Width           =   1215
      End
   End
   Begin VB.ComboBox cmbCur 
      Height          =   315
      ItemData        =   "frmAddContractPrice.frx":000C
      Left            =   7800
      List            =   "frmAddContractPrice.frx":000E
      Style           =   2  'Dropdown List
      TabIndex        =   11
      Top             =   480
      Width           =   3975
   End
   Begin VB.ComboBox cmbSup 
      Height          =   315
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   120
      Width           =   4575
   End
   Begin VB.ComboBox cmbGuest 
      Height          =   315
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   480
      Width           =   4575
   End
   Begin VB.ComboBox cmb1 
      Height          =   315
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   840
      Width           =   4575
   End
   Begin VB.ComboBox cmb2 
      Height          =   315
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   1200
      Width           =   4575
   End
   Begin VB.ComboBox cmbM 
      Height          =   315
      Left            =   7800
      Style           =   2  'Dropdown List
      TabIndex        =   9
      Top             =   120
      Width           =   3975
   End
   Begin MSFlexGridLib.MSFlexGrid grdPrice 
      Height          =   5535
      Left            =   120
      TabIndex        =   15
      Top             =   2040
      Width           =   12975
      _ExtentX        =   22886
      _ExtentY        =   9763
      _Version        =   393216
      WordWrap        =   -1  'True
      AllowBigSelection=   -1  'True
      AllowUserResizing=   3
   End
   Begin VB.TextBox txtItem 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      DataField       =   "SIC"
      DataSource      =   "DataCtl(0)"
      ForeColor       =   &H00000000&
      Height          =   225
      Left            =   360
      TabIndex        =   18
      Top             =   3480
      Width           =   1065
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Promotion:"
      Height          =   255
      Index           =   7
      Left            =   6360
      TabIndex        =   22
      Top             =   840
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Selling &Currency:"
      Height          =   255
      Index           =   6
      Left            =   6360
      TabIndex        =   10
      Top             =   480
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Supplier:"
      Height          =   255
      Index           =   5
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   1095
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Guest Config:"
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   2
      Top             =   480
      Width           =   1095
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Category &1:"
      Height          =   255
      Index           =   2
      Left            =   240
      TabIndex        =   4
      Top             =   840
      Width           =   1095
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Category &2:"
      Height          =   255
      Index           =   3
      Left            =   120
      TabIndex        =   6
      Top             =   1200
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Min/Max:"
      Height          =   255
      Index           =   4
      Left            =   6360
      TabIndex        =   8
      Top             =   120
      Width           =   1335
   End
   Begin VB.Label lbl 
      Caption         =   "Contract &Prices:"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   12
      Top             =   1680
      Width           =   1335
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Save"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Cancel"
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Edit"
      Index           =   1
      Begin VB.Menu edtmnu 
         Caption         =   "&Copy"
         Index           =   0
         Shortcut        =   ^C
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   2
      Begin VB.Menu optmnu 
         Caption         =   "&Add Row"
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Remove Row(s)"
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu optmnu 
         Caption         =   "Import Dates from &Costs"
         Index           =   3
      End
      Begin VB.Menu optmnu 
         Caption         =   "Import Dates from &Twin &Prices"
         Index           =   4
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   5
      End
      Begin VB.Menu optmnu 
         Caption         =   "Apply &Markup %"
         Enabled         =   0   'False
         Index           =   6
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   7
      End
      Begin VB.Menu optmnu 
         Caption         =   "Roun&d"
         Index           =   8
         Begin VB.Menu rndmnu 
            Caption         =   "Round &Up"
            Index           =   0
         End
         Begin VB.Menu rndmnu 
            Caption         =   "Round to &Nearest Number"
            Index           =   1
         End
         Begin VB.Menu rndmnu 
            Caption         =   "Round to Nearest &Dollar"
            Index           =   2
         End
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Promotion"
      Index           =   4
      Begin VB.Menu promnu 
         Caption         =   "Create &New Promotion"
         Index           =   0
      End
      Begin VB.Menu promnu 
         Caption         =   "Use &Existing Promotion"
         Index           =   1
      End
   End
End
Attribute VB_Name = "frmAddContractPrice"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const PriceFmt As String = "0.00;-0.00"

Dim Loading As Integer
Dim suptype As Integer
Dim conCur As String
Dim Callfrm As Form
Dim clp As String

' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long


Private Sub btnsel_Click(Index As Integer)
    Call flemnu_Click(Index)
End Sub

Private Sub cmb1_Click()
Dim txtSQL$

    cmb2.clear
    Select Case suptype
    Case 1, 10:
        txtSQL$ = "SELECT DISTINCT id, description FROM lookup, contract_detail WHERE type = 'BOARD ARRANGEMENT' AND id > 0 AND code1 = id AND contract_id = " & Me.tagData & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex) & " AND guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex) & " AND room_type_id = " & cmb1.ItemData(cmb1.ListIndex)
        Call LoadBox(cmb2, txtSQL$, 0)

    Case 12:
        txtSQL$ = "SELECT DISTINCT id, description FROM lookup, contract_detail WHERE type = 'MEAL ARRANGEMENT' AND id > 0 AND code1 = id AND contract_id = " & Me.tagData & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex) & " AND guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex) & " AND room_type_id = " & cmb1.ItemData(cmb1.ListIndex)
        Call LoadBox(cmb2, txtSQL$, 0)
        
    Case Else:
        txtSQL$ = "SELECT DISTINCT id, description FROM lookup, contract_detail WHERE type = 'FIT PRICE CATEGORY' AND id > 0 AND code1 = id AND contract_id = " & Me.tagData & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex) & " AND guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex) & " AND room_type_id = " & cmb1.ItemData(cmb1.ListIndex)
        Call LoadBox(cmb2, txtSQL$, 0)

    End Select
    
End Sub

Private Sub cmb2_Click()
Dim txtSQL$

    cmbM.clear
    
    txtSQL$ = "SELECT DISTINCT min_config, CONVERT(varchar(5), min_config) + ' - ' + CONVERT(varchar(5), max_config) FROM contract_detail WHERE contract_id = " & Me.tagData & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex) & " AND guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex) & " AND room_type_id = " & cmb1.ItemData(cmb1.ListIndex) & " AND code1 = " & cmb2.ItemData(cmb2.ListIndex)
    Call LoadBox(cmbM, txtSQL$, 0)
    
End Sub

Private Sub cmbCur_Click()

    Call loadPrices
    
End Sub

Private Sub cmbGuest_Click()
Dim txtSQL$

    cmb1.clear
    Select Case suptype
    Case 1:
        txtSQL$ = "SELECT DISTINCT id, description FROM lookup, contract_detail WHERE type = 'HOTEL CATEGORY' AND id > 0 AND room_type_id = id AND contract_id = " & Me.tagData & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex) & " AND guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex)
        Call LoadBox(cmb1, txtSQL$, 0)
    Case 2:
        txtSQL$ = "SELECT DISTINCT id, description FROM lookup, contract_detail WHERE type = 'TRANSFER CATEGORY' AND id > 0 AND room_type_id = id AND contract_id = " & Me.tagData & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex) & " AND guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex)
        Call LoadBox(cmb1, txtSQL$, 0)
    Case 3:
        txtSQL$ = "SELECT DISTINCT id, description FROM lookup, contract_detail WHERE type = 'GUIDE CATEGORY' AND id > 0 AND room_type_id = id AND contract_id = " & Me.tagData & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex) & " AND guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex)
        Call LoadBox(cmb1, txtSQL$, 0)
    Case 4:
        txtSQL$ = "SELECT DISTINCT id, description FROM lookup, contract_detail WHERE type = 'BUS CATEGORY' AND id > 0 AND room_type_id = id AND contract_id = " & Me.tagData & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex) & " AND guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex)
        Call LoadBox(cmb1, txtSQL$, 0)
    Case 5:
        txtSQL$ = "SELECT DISTINCT id, description FROM lookup, contract_detail WHERE type = 'MISC CATEGORY' AND id > 0 AND room_type_id = id AND contract_id = " & Me.tagData & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex) & " AND guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex)
        Call LoadBox(cmb1, txtSQL$, 0)
    Case 6:
        txtSQL$ = "SELECT DISTINCT id, description FROM lookup, contract_detail WHERE type = 'RAIL CATEGORY' AND id > 0 AND room_type_id = id AND contract_id = " & Me.tagData & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex) & " AND guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex)
        Call LoadBox(cmb1, txtSQL$, 0)
    Case 10:
        txtSQL$ = "SELECT DISTINCT id, description FROM lookup, contract_detail WHERE type = 'CRUISE CATEGORY' AND room_type_id = id AND contract_id = " & Me.tagData & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex) & " AND guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex)
        Call LoadBox(cmb1, txtSQL$, 0)
    Case 11:
        txtSQL$ = "SELECT DISTINCT id, description FROM lookup, contract_detail WHERE type = 'CAR CATEGORY' AND id > 0 AND room_type_id = id AND contract_id = " & Me.tagData & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex) & " AND guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex)
        Call LoadBox(cmb1, txtSQL$, 0)
    Case 12:
        txtSQL$ = "SELECT DISTINCT id, description FROM lookup, contract_detail WHERE type = 'RAIL CATEGORY' AND room_type_id = id AND contract_id = " & Me.tagData & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex) & " AND guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex)
        Call LoadBox(cmb1, txtSQL$, 0)
        
    Case Else
        cmb1.AddItem ""
        cmb1.ItemData(0) = 0
        cmb1.ListIndex = 0
        
    End Select
    
End Sub

Private Sub cmbM_Click()
    
    Call loadPrices
    
End Sub

Private Sub cmbSale_Click()
     
     Call loadPrices

End Sub

Private Sub cmbSup_Click()
Dim txtSQL$

    cmbGuest.clear
    Select Case suptype
    Case 1, 8, 10, 12:
        txtSQL$ = "SELECT DISTINCT contract_detail.guest_config_id, guest_desc FROM contract_detail, supplier_guest_config_view WHERE contract_detail.guest_config_id = supplier_guest_config_view.guest_config_id AND contract_id = " & Me.tagData & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex)
        Call LoadBox(cmbGuest, txtSQL$, 0)
        
    Case Else
        txtSQL$ = "SELECT DISTINCT guest_config_id FROM contract_detail WHERE contract_id = " & Me.tagData & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Do Until RECSET(0).EOF
                If RECSET(0)("guest_config_id") = 1 Then
                    cmbGuest.AddItem "Per Item"
                    cmbGuest.ItemData(cmbGuest.NewIndex) = 1
                Else
                    cmbGuest.AddItem "Per Person"
                    cmbGuest.ItemData(cmbGuest.NewIndex) = 2
                End If
                RECSET(0).MoveNext
            Loop
            If cmbGuest.ListCount > 0 Then
                cmbGuest.ListIndex = 0
            End If
        Else
            cmbGuest.AddItem ""
            cmbGuest.ItemData(0) = 0
            cmbGuest.ListIndex = 0
        End If
        
    End Select
End Sub

Private Sub edtmnu_Click(Index As Integer)

    If TypeOf Screen.ActiveControl Is MSFlexGrid Then
        Clipboard.SetText Screen.ActiveControl.clip
    End If
    
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$
Dim i As Integer
Dim k As Integer

    Select Case Index
    Case 0: 'Save
        
        If MsgBox("Do you wish to save these prices for multiple currencies?", vbYesNo, "Prices") = vbYes Then
            
            frmSaleCurr.Show vbModal
            
            If frmSaleCurr.Tag = 1 Then
                        
                gDB.BeginTrans
                For k = 0 To frmSaleCurr.lstCurrency.ListCount - 1
                    'kc D?, 7 November 2008
                    'remove check for 1st item in list
                    If frmSaleCurr.lstCurrency.Selected(k) = True Then
                        If gMODIFY = True Then
                            txtSQL$ = "DELETE FROM dbo.contract_price WHERE contract_id = " & Val(Me.tagData) & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex) & " AND guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex) & " AND room_type_id = " & cmb1.ItemData(cmb1.ListIndex) & " AND code1 = " & cmb2.ItemData(cmb2.ListIndex) & " AND min_config = " & cmbM.ItemData(cmbM.ListIndex) & " AND sale_curr = '" & Trim(Left(frmSaleCurr.lstCurrency.List(k), InStr(frmSaleCurr.lstCurrency.List(k), "-") - 1)) & "' AND sale_code = '" & Trim$(cmbSale.Text) & "'"
                            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                                gDB.RollbackTrans
                                Exit Sub
                            End If
                        End If
                        For i = 1 To grdPrice.Rows - 1
                            If Len(grdPrice.TextMatrix(i, 1)) > 0 Then
                                txtSQL$ = "INSERT INTO dbo.contract_price (contract_id, supplier_id, guest_config_id, room_type_id, code1, start_date, end_date, min_config, price_desc, sale_code, sale_curr, price, non_commission, gst, wkend_price, wkend_non_comm, wkend_gst, extend_price, extend_gst, markup, min_comm, max_comm, exchange) VALUES "
                                txtSQL$ = txtSQL$ & "(" & Val(Me.tagData) & ", " & cmbSup.ItemData(cmbSup.ListIndex) & ", " & cmbGuest.ItemData(cmbGuest.ListIndex) & ", " & cmb1.ItemData(cmb1.ListIndex) & ", " & cmb2.ItemData(cmb2.ListIndex) & ", '" & grdPrice.TextMatrix(i, 1) & "', '" & grdPrice.TextMatrix(i, 2) & "', " & cmbM.ItemData(cmbM.ListIndex) & _
                                            ", " & grdPrice.RowData(i) & ", '" & cmbSale.Text & "', '" & Trim(Left(frmSaleCurr.lstCurrency.List(k), InStr(frmSaleCurr.lstCurrency.List(k), "-") - 1)) & "', " & Val(grdPrice.TextMatrix(i, 7)) & ", " & Val(grdPrice.TextMatrix(i, 8)) & ", " & Val(grdPrice.TextMatrix(i, 16)) & ", " & Val(grdPrice.TextMatrix(i, 13)) & _
                                            ", " & Val(grdPrice.TextMatrix(i, 14)) & ", " & Val(grdPrice.TextMatrix(i, 15)) & ", " & Val(grdPrice.TextMatrix(i, 16)) & ", " & Val(grdPrice.TextMatrix(i, 17)) & ", " & Val(grdPrice.TextMatrix(i, 5)) & ", " & Val(grdPrice.TextMatrix(i, 9)) & ", " & Val(grdPrice.TextMatrix(i, 10)) & ", " & Format(grdPrice.TextMatrix(i, 4), "0.00000000") & ")"
                                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                                    gDB.RollbackTrans
                                    Exit Sub
                                End If
                            End If
                        Next i
                    End If
                Next k
                gDB.CommitTrans
                MsgBox "Your Data has been Successfully Saved.", vbOKOnly, "Prices"
                Call enableCntrl(1)
            End If
            
            Unload frmSaleCurr
        Else
            gDB.BeginTrans
            If gMODIFY = True Then
                txtSQL$ = "DELETE FROM dbo.contract_price WHERE contract_id = " & Val(Me.tagData) & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex) & " AND guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex) & " AND room_type_id = " & cmb1.ItemData(cmb1.ListIndex) & " AND code1 = " & cmb2.ItemData(cmb2.ListIndex) & " AND min_config = " & cmbM.ItemData(cmbM.ListIndex) & " AND sale_curr = '" & Trim$(Left$(cmbCur.Text, InStr(cmbCur.Text, "-") - 1)) & "' AND sale_code = '" & Trim$(cmbSale.Text) & "'"
                
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
            End If
            ' edited to use sale_code
            For i = 1 To grdPrice.Rows - 1
                If Len(grdPrice.TextMatrix(i, 1)) > 0 Then ' edited to use sale_code
                    txtSQL$ = "INSERT INTO dbo.contract_price (contract_id, supplier_id, guest_config_id, room_type_id, code1, start_date, end_date, min_config, price_desc, sale_code, sale_curr, price, non_commission, gst, wkend_price, wkend_non_comm, wkend_gst, extend_price, extend_gst, markup, min_comm, max_comm, exchange) VALUES "
                    txtSQL$ = txtSQL$ & "(" & Val(Me.tagData) & ", " & cmbSup.ItemData(cmbSup.ListIndex) & ", " & cmbGuest.ItemData(cmbGuest.ListIndex) & ", " & cmb1.ItemData(cmb1.ListIndex) & ", " & cmb2.ItemData(cmb2.ListIndex) & ", '" & grdPrice.TextMatrix(i, 1) & "', '" & grdPrice.TextMatrix(i, 2) & "', " & cmbM.ItemData(cmbM.ListIndex) & ", " & grdPrice.RowData(i) & ", '" & cmbSale.Text & "', '" & Trim$(Left$(cmbCur.Text, InStr(cmbCur.Text, "-") - 1)) & "', " & Val(grdPrice.TextMatrix(i, 7)) & ", " & Val(grdPrice.TextMatrix(i, 8)) & ", " & Val(grdPrice.TextMatrix(i, 16)) & ", " & Val(grdPrice.TextMatrix(i, 13)) & ", " & Val(grdPrice.TextMatrix(i, 14)) & ", " & Val(grdPrice.TextMatrix(i, 15)) & ", " & Val(grdPrice.TextMatrix(i, 16)) & ", " & Val(grdPrice.TextMatrix(i, 17)) & ", " & Val(grdPrice.TextMatrix(i, 5)) & ", " & Val(grdPrice.TextMatrix(i, 9)) & ", " & Val(grdPrice.TextMatrix(i, 10)) & ", " & Format(grdPrice.TextMatrix(i, 4), "0.00000000") & ")"
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                End If
            Next i
            gDB.CommitTrans
            MsgBox "Your Data has been Successfully Saved.", vbOKOnly, "Prices"
            Call enableCntrl(1)
            
        End If
        
    Case 1:
    
    Case 2:
        Unload Me
    End Select
    
End Sub

Private Sub Form_Activate()
Dim txtSQL$
    
    If Loading Then
        suptype = Callfrm.grdCnt.TextMatrix(Callfrm.grdCnt.row, 8)
        
        conCur = Callfrm.grdCnt.TextMatrix(Callfrm.grdCnt.row, 10)
        
        txtSQL$ = "SELECT DISTINCT contract_detail.supplier_id, name + ' ' + city_name FROM contract_detail, supplier_view WHERE contract_detail.supplier_id = supplier_view.supplier_id AND contract_id = " & Me.tagData
        Call LoadBox(cmbSup, txtSQL$, 0)
        
        Call ChooseItem(cmbSup, Val(cmbSup.Tag))
        Call ChooseItem(cmbGuest, Val(cmbGuest.Tag))
        Call ChooseItem(cmb1, Val(cmb1.Tag))
        Call ChooseItem(cmb2, Val(cmb2.Tag))
        Call ChooseItem(cmbM, Val(cmbM.Tag))
        Call ChooseText_wDash(cmbCur, cmbCur.Tag)
        Select Case suptype
        Case 1, 10, 12:     'Hotel, Cruise, Rail
            lbl(4).Caption = "&Min/Max Nights:"
                        
        Case 11:     'Car Rental
            lbl(4).Caption = "&Min/Max Days:"
            
        Case Else:
            lbl(4).Caption = "&Min/Max Pax:"
            
        End Select
        
        txtSQL$ = "SELECT DISTINCT 0, sale_code FROM contract_price WHERE contract_id = " & Me.tagData & " ORDER BY sale_code"
        Call LoadBox(cmbSale, txtSQL$, -1)
        If cmbSale.ListCount <= 0 Then
            cmbSale.AddItem ""
            cmbSale.ListIndex = 0
        End If
    
        Loading = False
        Call loadPrices
    End If
    
End Sub

Private Sub Form_Load()
Dim txtSQL$

    Loading = True
    gCHANGE = False
    
    Call InitForm(Me)
    Call PlaceForm(Me)
    Set Callfrm = Screen.ActiveForm
        
    grdPrice.Cols = 18
    grdPrice.RowHeight(0) = 450
    grdPrice.ColWidth(0) = 100
    grdPrice.ColWidth(1) = 1100
    grdPrice.ColWidth(2) = 1100
    grdPrice.ColWidth(5) = 650
    
    grdPrice.Rows = 2
    clp = "Start Date" & vbTab & "End Date " & vbTab & "Pax Type" & vbTab & "Exchange" & vbTab & "Markup" & vbTab & "Cost" & vbTab & "Price" & vbTab & "Non-Comm" & vbTab & "Min Comm" & vbTab & "Max Comm" & vbTab & "GST" & vbTab & "Wkend Cost" & vbTab & "Wkend Price" & vbTab & "Wkend Non-Comm" & vbTab & "Wkend GST" & vbTab & "Extend Price" & vbTab & "Extend GST"
    grdPrice.row = 0
    grdPrice.col = 1
    grdPrice.ColSel = grdPrice.Cols - 1
    grdPrice.clip = clp
    grdPrice.row = 1
    
    txtSQL$ = "SELECT DISTINCT 0, currency_code + ' - ' + description, currency_code FROM curr WHERE base_currency = '" & gCurr & "' AND currency_type = 2 ORDER BY currency_code"
    Call LoadBox(cmbCur, txtSQL$, 0)
    
    Call enableCntrl(1)
    
End Sub

Private Sub loadPrices()
Dim txtSQL$
Dim rcds&

    If Loading Then Exit Sub
    
    grdPrice.Rows = 2
    Select Case suptype
    Case 1, 10, 12:
        txtSQL$ = "SELECT price_desc, start_date, end_date, lookup.description, exchange, markup, CONVERT(money, 0) as cost, price, non_commission, min_comm, max_comm, GST, CONVERT(money,0) as wkend_cost, wkend_price, wkend_non_comm, wkend_GST, extend_price, extend_GST FROM contract_price, lookup WHERE contract_id = " & Me.tagData & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex) & " AND guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex) & " AND room_type_id = " & cmb1.ItemData(cmb1.ListIndex) & " AND code1 = " & cmb2.ItemData(cmb2.ListIndex) & " AND min_config = " & Val(Split(cmbM.List(cmbM.ListIndex), "-")(0)) & " AND sale_curr = '" & Trim$(Left$(cmbCur.Text, InStr(cmbCur.Text, "-") - 1)) & "' AND sale_code = '" & cmbSale.Text & "' AND price_desc = lookup.id AND lookup.type = 'FIT PRICE CATEGORY'"
        If optSort(0).Value = True Then
            txtSQL$ = txtSQL$ & " ORDER BY start_date, price_desc"
        ElseIf optSort(1).Value = True Then
            txtSQL$ = txtSQL$ & " ORDER BY price_desc, start_date"
        ElseIf optSort(2).Value = True Then
            txtSQL$ = txtSQL$ & " ORDER BY cost, price_desc, start_date"
        End If
    Case Else:
        txtSQL$ = "SELECT price_desc, start_date, end_date, lookup.description, exchange, markup, CONVERT(money, 0) as cost, price, non_commission, min_comm, max_comm, GST, CONVERT(money,0) as wkend_cost, wkend_price, wkend_non_comm, wkend_GST, extend_price, extend_GST FROM contract_price, lookup WHERE contract_id = " & Me.tagData & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex) & " AND guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex) & " AND room_type_id = " & cmb1.ItemData(cmb1.ListIndex) & " AND code1 = " & cmb2.ItemData(cmb2.ListIndex) & " AND min_config = " & Val(Split(cmbM.List(cmbM.ListIndex), "-")(0)) & " AND sale_curr = '" & Trim$(Left$(cmbCur.Text, InStr(cmbCur.Text, "-") - 1)) & "' AND sale_code = '" & cmbSale.Text & "' AND code1 = lookup.id AND lookup.type = 'FIT PRICE CATEGORY'"
        If optSort(0).Value = True Then
            txtSQL$ = txtSQL$ & " ORDER BY start_date, code1"
        ElseIf optSort(1).Value = True Then
            txtSQL$ = txtSQL$ & " ORDER BY code1, start_date"
        ElseIf optSort(2).Value = True Then
            txtSQL$ = txtSQL$ & " ORDER BY cost, code1, start_date"
        End If
    End Select
    rcds& = LoadGrid(grdPrice, txtSQL, clp)
    If rcds& > 0 Then
        gMODIFY = True
    End If
    
End Sub

Private Sub loadCosts()
Dim txtSQL$
Dim inTxt$
Dim i       As Integer
Dim j       As Integer
Dim k       As Integer
Dim curFlag As Boolean
Dim splt    As Boolean
Dim stDate  As Date
Dim endDate As Date
Dim rcds&

    stDate = "1 JAN 1900"
    endDate = "1 JAN 1900"
    
    Select Case suptype
    Case 1, 8, 10, 12:
        txtSQL$ = "SELECT price_desc, start_date, end_date, lookup.description, CONVERT(real, 1.0) as exchange, CONVERT(real, 0.0) as markup, CONVERT(money, 0) as cost, CONVERT(money, 0) as price, CONVERT(money, 0) as non_commission, CONVERT(real, 0.0) as min_comm, CONVERT(real, 10.0) as max_comm, CONVERT(money, 0) as GST, CONVERT(money,0) as wkend_cost, CONVERT(money, 0) as wkend_price, CONVERT(money, 0) as wkend_non_comm, CONVERT(money, 0) as wkend_GST, CONVERT(money, 0) as extend_price, CONVERT(money, 0) as extend_GST"
        txtSQL$ = txtSQL$ & " FROM contract_detail, lookup WHERE contract_id = " & Me.tagData & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex) & " AND guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex) & " AND room_type_id = " & cmb1.ItemData(cmb1.ListIndex) & " AND code1 = " & cmb2.ItemData(cmb2.ListIndex) & " AND min_config = " & Val(Split(cmbM.List(cmbM.ListIndex), "-")(0)) & " AND price_desc = lookup.id AND lookup.type = 'FIT PRICE CATEGORY'"
    Case Else:
        txtSQL$ = "SELECT price_desc, start_date, end_date, lookup.description, CONVERT(real, 1.0) as exchange, CONVERT(real, 0.0) as markup, CONVERT(money, 0) as cost, CONVERT(money, 0) as price, CONVERT(money, 0) as non_commission, CONVERT(real, 0.0) as min_comm, CONVERT(real, 10.0) as max_comm, CONVERT(money, 0) as GST, CONVERT(money,0) as wkend_cost, CONVERT(money, 0) as wkend_price, CONVERT(money, 0) as wkend_non_comm, CONVERT(money, 0) as wkend_GST, CONVERT(money, 0) as extend_price, CONVERT(money, 0) as extend_GST"
        txtSQL$ = txtSQL$ & " FROM contract_detail, lookup WHERE contract_id = " & Me.tagData & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex) & " AND guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex) & " AND room_type_id = " & cmb1.ItemData(cmb1.ListIndex) & " AND code1 = " & cmb2.ItemData(cmb2.ListIndex) & " AND min_config = " & Val(Split(cmbM.List(cmbM.ListIndex), "-")(0)) & " AND code1 = lookup.id AND lookup.type = 'FIT PRICE CATEGORY'"
    End Select
    If optSort(0).Value = True Then
        txtSQL$ = txtSQL$ & " ORDER BY start_date, price_desc"
    ElseIf optSort(1).Value = True Then
        txtSQL$ = txtSQL$ & " ORDER BY price_desc, start_date"
    ElseIf optSort(2).Value = True Then
        txtSQL$ = txtSQL$ & " ORDER BY cost, price_desc, start_date"
    End If
    rcds& = LoadGrid(grdPrice, txtSQL, clp)
    If rcds& > 0 Then
        gMODIFY = True
    End If
    
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)

    If btnSel(0).enabled = True Then
        If MsgBox("Would you like to Save your Changes before Closing?", vbYesNo, GetAppTitle) = vbYes Then
            Call flemnu_Click(0)
        End If
    End If
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub grdPrice_DblClick()

    Call EditValue
    
End Sub

Private Sub grdPrice_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        Call EditValue
    End If
    
End Sub

Private Sub grdPrice_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
Dim inval As String
Dim i As Integer
    If grdPrice.col = 5 Then
        If Button = vbRightButton Then
            Call EditValue
        End If
    ElseIf grdPrice.col > 6 And grdPrice.col <> 12 Then
        If Button = vbRightButton Then
           PopupMenu mnu(2)
        End If
    End If
    
End Sub

Private Sub optmnu_Click(Index As Integer)
Dim i       As Integer
Dim inBox   As Integer
Dim inval   As String
Dim inTxt   As String
Dim txtSQL  As String
Dim stDate  As Date
Dim endDate As Date
Dim cib     As New clsInputBox
Dim m       As VbMsgBoxResult

    Select Case Index
    Case 0:     'Add New Pricing Row to the Grid
        If Trim$(grdPrice.TextMatrix(1, 1)) = "" Then
            MsgBox "Previous date ranges must already exist to use this function.", vbOK, "Add Row"
            Exit Sub
        End If
        If IsDate(grdPrice.TextMatrix(grdPrice.row, 1)) Then
            stDate = grdPrice.TextMatrix(grdPrice.row, 1)
        Else
            stDate = Format(Now, gDateFmt)
        End If
        inTxt = fGetDate("Select a Start Date", Format(stDate, gDateFmt))
        If IsDate(inTxt) Then
            stDate = Format(inTxt, gDateFmt)
        Else
            Exit Sub
        End If
        If IsDate(grdPrice.TextMatrix(grdPrice.row, 2)) Then
            endDate = grdPrice.TextMatrix(grdPrice.row, 2)
        Else
            endDate = Format(Now, gDateFmt)
        End If
        'ph mod1269 16.03.2005 Checking that end date is not before start date.
        inTxt = fGetDate("Select an End Date", Format(endDate, gDateFmt))
        If IsDate(inTxt) Then
            endDate = Format(inTxt, gDateFmt)
            If stDate > endDate Then
                MsgBox "End Date cannot be earlier than Start Date.", vbInformation, GetAppTitle
                Exit Sub
            End If
        Else
            Exit Sub
        End If
        
        i = grdPrice.row + 1
        Call grdPrice.AddItem("", i)
        grdPrice.TextMatrix(i, 1) = Format(stDate, gDateFmt)
        grdPrice.TextMatrix(i, 2) = Format(endDate, gDateFmt)
        Select Case suptype
        Case 1, 8, 10, 12:
            grdPrice.TextMatrix(i, 3) = grdPrice.TextMatrix(i - 1, 3)
        Case Else:
            grdPrice.TextMatrix(i, 3) = cmb2.List(cmb2.ListIndex)
        End Select
        grdPrice.TextMatrix(i, 4) = grdPrice.TextMatrix(i - 1, 4)
        grdPrice.TextMatrix(i, 6) = Format(0, PriceFmt)
        grdPrice.TextMatrix(i, 12) = Format(0, PriceFmt)
        grdPrice.TextMatrix(i, 10) = 10
        
         Select Case suptype
        Case 1, 8, 10, 12:
            grdPrice.RowData(i) = grdPrice.RowData(i - 1)
        Case Else:
            If cmbGuest.ItemData(cmbGuest.ListIndex) = 1 Then
                grdPrice.RowData(i) = 1
            Else
                grdPrice.RowData(i) = 2
            End If
        End Select
        btnSel(0).enabled = True
        
    Case 1:     'Remove Pricing Row From Grid
        For i = grdPrice.rowsel To grdPrice.row Step -1
            If grdPrice.Rows <= 2 Then
                Call CLEARGrid(grdPrice, clp)
                Exit For
            End If
            grdPrice.RemoveItem (i)
        Next i
        Call enableCntrl(0)
        btnSel(0).enabled = True
        
    Case 2:     'Dash
    
    Case 3:     'import cost items
        If flemnu(0).enabled = True Then
            inBox = MsgBox("Would you like to save your work before Continuing?", vbYesNoCancel, "Import Costs")
            Select Case inBox
            Case vbYes:
                Call flemnu_Click(0)
            Case vbNo:
                'Do nothing
            Case vbCancel:
                Exit Sub
            End Select
        End If
        If grdPrice.TextMatrix(1, 1) = "" Then
            Call loadCosts
            btnSel(0).enabled = True
        Else
            MsgBox "Cost Date Ranges cannot be imported once prices already exist for this selection!", vbOKOnly, "Import Prices"
            Exit Sub
        End If
        
    Case 4:     'Import Prices
        If flemnu(0).enabled = True Then
            inBox = MsgBox("Would you like to save your work before Continuing?", vbYesNoCancel, "Import Costs")
            Select Case inBox
            Case vbYes:
                Call flemnu_Click(0)
            Case vbNo:
                'Do nothing
            Case vbCancel:
                Exit Sub
            End Select
        End If
        
        If grdPrice.TextMatrix(1, 1) = "" Then
            gDB.BeginTrans
            
            txtSQL = "SELECT * FROM contract_price WHERE contract_id = " & Me.tagData & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex) & " AND guest_config_id = 1 AND room_type_id = " & cmb1.ItemData(cmb1.ListIndex) & " AND code1 = " & cmb2.ItemData(cmb2.ListIndex) & " AND min_config = " & cmbM.ItemData(cmbM.ListIndex) & " AND sale_curr = '" & Trim$(Left$(cmbCur.Text, InStr(cmbCur.Text, "-") - 1)) & "' ORDER BY price_desc, start_date"
            If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
                Do Until RECSET(0).EOF
                    txtSQL = "INSERT INTO contract_price (contract_id, supplier_id, guest_config_id, room_type_id, code1, start_date, end_date, min_config, price_desc,  sale_code, sale_curr, price, non_commission, gst, wkend_price, wkend_non_comm, wkend_gst, extend_price, extend_gst, markup, min_comm, max_comm, exchange) VALUES "
                    txtSQL = txtSQL & "(" & Me.tagData & ", " & cmbSup.ItemData(cmbSup.ListIndex) & ", " & cmbGuest.ItemData(cmbGuest.ListIndex) & ", " & cmb1.ItemData(cmb1.ListIndex) & ", " & cmb2.ItemData(cmb2.ListIndex) & ", '" & Format(RECSET(0)("start_date"), gDateFmt) & "', '" & Format(RECSET(0)("end_date"), gDateFmt) & "', " & cmbM.ItemData(cmbM.ListIndex) & ", " & RECSET(0)("price_desc") & " , '" & RECSET(0)("sale_code") & "', '" & Trim$(Left$(cmbCur.Text, InStr(cmbCur.Text, "-") - 1)) & "'," & RECSET(0)("price") & "," & RECSET(0)("non_commission") & ", " & RECSET(0)("gst") & ", " & RECSET(0)("wkend_price") & ", " & RECSET(0)("wkend_non_comm") & ", " & RECSET(0)("wkend_gst") & ", " & RECSET(0)("extend_price") & ", " & RECSET(0)("extend_gst") & ", " & RECSET(0)("markup") & ", " & RECSET(0)("min_comm") & ", " & RECSET(0)("max_comm") & ", " & Format(RECSET(0)("exchange"), "0.00000000") & ")"
                    If ATTEMPT(1, TRANSACTION, txtSQL, True) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                    RECSET(0).MoveNext
                Loop
            End If
            gDB.CommitTrans
            Call loadPrices
            btnSel(0).enabled = True
        Else
            MsgBox "Prices cannot be imported once prices already exist for this selection!", vbOKOnly, "Import Prices"
            Exit Sub
        End If
    Case 6:     'Apply Markup %
        With cib
            .BoxCaption = "Markup"
            .BoxPromptText = "Enter a Markup %:"
            .BoxDataType = ibxDouble
            .ShowDataTypeDescription = False
            .InputBoxValue "", inval, m
        End With
        If m = vbCancel Then Exit Sub
        For i = 1 To grdPrice.Rows - 1
            grdPrice.TextMatrix(i, 5) = inval
            If Val(grdPrice.TextMatrix(i, 6)) <> 0 Then
                grdPrice.TextMatrix(i, 7) = Format(Val(grdPrice.TextMatrix(i, 6)) * (1 + Val(inval) / 100), PriceFmt)
            End If
            If Val(grdPrice.TextMatrix(i, 12)) <> 0 Then
                grdPrice.TextMatrix(i, 13) = Format(Val(grdPrice.TextMatrix(i, 12)) * (1 + Val(inval) / 100), PriceFmt)
            End If
        Next i
        Call enableCntrl(0)
        btnSel(0).enabled = True
    End Select
    
End Sub

Private Sub optSort_Click(Index As Integer)

    Call loadPrices
    
End Sub

Private Sub EditValue()
Dim inval As String
Dim i As Integer
Dim invalidDate As Boolean
Dim oldDate As String
Dim txtSQL$
Dim cib     As New clsInputBox
Dim m       As VbMsgBoxResult

    'EditValue will prompt the user to change the Value of a Cell of grdPrice
    Select Case grdPrice.col
    Case 1, 2:      'Date Columns
        invalidDate = False
        oldDate = grdPrice.TextMatrix(grdPrice.row, grdPrice.col)
        inval = fGetDate("Enter a Value for " & grdPrice.TextMatrix(0, grdPrice.col), grdPrice.TextMatrix(grdPrice.row, grdPrice.col))
        If IsDate(inval) Then
            If grdPrice.row = grdPrice.rowsel Then
                grdPrice.TextMatrix(grdPrice.row, grdPrice.col) = Format(inval, gDateFmt)
                'ph Called Twice. -> Call enableCntrl(0)
                'ph mod1269 16.03.2005 Adds verification that Start Date < End Date
                If CalcLen(grdPrice.TextMatrix(grdPrice.row, 2)) > 1 And CalcLen(grdPrice.TextMatrix(grdPrice.row, 1)) > 1 Then
                    If CDate(grdPrice.TextMatrix(grdPrice.row, 1)) > CDate(grdPrice.TextMatrix(grdPrice.row, 2)) Then
                        invalidDate = True
                        grdPrice.TextMatrix(grdPrice.row, grdPrice.col) = oldDate
                    End If
                End If
            ElseIf grdPrice.row < grdPrice.rowsel Then
                For i = grdPrice.row To grdPrice.rowsel
                    oldDate = grdPrice.TextMatrix(i, grdPrice.col)
                    'ph change PriceFmt to gDateFmt. Bug? -> grdPrice.TextMatrix(i, grdPrice.col) = Format(inval, PriceFmt)
                    grdPrice.TextMatrix(i, grdPrice.col) = Format(inval, gDateFmt)
                    'ph mod1269
                    If CalcLen(grdPrice.TextMatrix(i, 2)) > 1 And CalcLen(grdPrice.TextMatrix(i, 1)) > 1 Then
                        If CDate(grdPrice.TextMatrix(i, 1)) > CDate(grdPrice.TextMatrix(i, 2)) Then
                            invalidDate = True
                            grdPrice.TextMatrix(i, grdPrice.col) = oldDate
                        End If
                    End If
                Next i
            Else
                For i = grdPrice.row To grdPrice.rowsel Step -1
                    oldDate = grdPrice.TextMatrix(i, grdPrice.col)
                    'ph grdPrice.TextMatrix(i, grdPrice.col) = Format(inval, PriceFmt)
                    grdPrice.TextMatrix(i, grdPrice.col) = Format(inval, gDateFmt)
                    'ph mod1269
                    If CalcLen(grdPrice.TextMatrix(i, 2)) > 1 And CalcLen(grdPrice.TextMatrix(i, 1)) > 1 Then
                        If CDate(grdPrice.TextMatrix(i, 1)) > CDate(grdPrice.TextMatrix(i, 2)) Then
                            invalidDate = True
                            grdPrice.TextMatrix(i, grdPrice.col) = oldDate
                        End If
                    End If
                Next i
            End If
            
            'ph mod1269
            If invalidDate Then
                MsgBox "End Date cannot be earlier than Start Date.", vbInformation, GetAppTitle
                Call EditValue
            Else
                Call enableCntrl(0)
            End If
        End If
        
    Case 5, 9, 10: 'Markup, Min/Max Comm
        If grdPrice.row = grdPrice.rowsel Then
            With cib
                .Initialise
                .BoxCaption = grdPrice.TextMatrix(0, grdPrice.col)
                .BoxPromptText = "Enter a Value for " & grdPrice.TextMatrix(0, grdPrice.col)
                .BoxDataType = ibxDouble
                .ShowDataTypeDescription = False
                .InputBoxValue grdPrice.TextMatrix(grdPrice.row, grdPrice.col), inval, m
            End With
            If m <> vbCancel Then
                grdPrice.TextMatrix(grdPrice.row, grdPrice.col) = inval
                If grdPrice.col = 5 Then 'recalculte prices and Wknd price if markup changes
                    If Val(grdPrice.TextMatrix(grdPrice.row, 6)) > 0 Then
                        grdPrice.TextMatrix(grdPrice.row, 7) = Format(grdPrice.TextMatrix(grdPrice.row, 6) + (grdPrice.TextMatrix(grdPrice.row, 6) * grdPrice.TextMatrix(grdPrice.row, 5) / 100), PriceFmt)
                    End If
                    If Val(grdPrice.TextMatrix(grdPrice.row, 17)) > 0 Then
                        grdPrice.TextMatrix(grdPrice.row, 13) = Format(grdPrice.TextMatrix(grdPrice.row, 12) + (grdPrice.TextMatrix(grdPrice.row, 12) * grdPrice.TextMatrix(grdPrice.row, 5) / 100), PriceFmt)
                    End If
                End If
                Call enableCntrl(0)
            End If
        Else
            With cib
                .Initialise
                .BoxCaption = grdPrice.TextMatrix(0, grdPrice.col)
                .BoxPromptText = "Enter a Value for " & grdPrice.TextMatrix(0, grdPrice.col)
                .BoxDataType = ibxDouble
                .ShowDataTypeDescription = False
                .InputBoxValue "", inval, m
            End With
            If m <> vbCancel Then
                If grdPrice.row < grdPrice.rowsel Then
                    For i = grdPrice.row To grdPrice.rowsel
                        grdPrice.TextMatrix(i, grdPrice.col) = inval
                        If grdPrice.col = 5 Then
                            If Val(grdPrice.TextMatrix(i, 6)) > 0 Then
                                grdPrice.TextMatrix(i, 7) = Format(grdPrice.TextMatrix(i, 6) + (grdPrice.TextMatrix(i, 6) * grdPrice.TextMatrix(i, 5) / 100), PriceFmt)
                            End If
                            If Val(grdPrice.TextMatrix(i, 12)) > 0 Then
                                grdPrice.TextMatrix(i, 13) = Format(grdPrice.TextMatrix(i, 12) + (grdPrice.TextMatrix(i, 12) * grdPrice.TextMatrix(i, 5) / 100), PriceFmt)
                            End If
                        End If
                    Next i
                Else
                    For i = grdPrice.row To grdPrice.rowsel Step -1
                        grdPrice.TextMatrix(i, grdPrice.col) = inval
                        If grdPrice.col = 5 Then
                            If Val(grdPrice.TextMatrix(i, 6)) > 0 Then
                                grdPrice.TextMatrix(i, 7) = Format(grdPrice.TextMatrix(i, 6) + (grdPrice.TextMatrix(i, 6) * grdPrice.TextMatrix(i, 5) / 100), PriceFmt)
                            End If
                            If Val(grdPrice.TextMatrix(i, 12)) > 0 Then
                                grdPrice.TextMatrix(i, 13) = Format(grdPrice.TextMatrix(i, 12) + (grdPrice.TextMatrix(i, 12) * grdPrice.TextMatrix(i, 5) / 100), PriceFmt)
                            End If
                        End If
                    Next i
                End If
                Call enableCntrl(0)
            End If
        End If
            
    Case 7, 8, 11, 13, 14, 15, 16, 17:
        If grdPrice.row = grdPrice.rowsel Then
            With cib
                .Initialise
                .BoxCaption = grdPrice.TextMatrix(0, grdPrice.col)
                .BoxPromptText = "Enter a Value for " & grdPrice.TextMatrix(0, grdPrice.col)
                .BoxDataType = ibxDouble
                .ShowDataTypeDescription = False
                .InputBoxValue grdPrice.TextMatrix(grdPrice.row, grdPrice.col), inval, m
            End With
            If m <> vbCancel Then
                grdPrice.TextMatrix(grdPrice.row, grdPrice.col) = Format(inval, PriceFmt)
                Call enableCntrl(0)
            End If
        Else
            With cib
                .Initialise
                .BoxCaption = grdPrice.TextMatrix(0, grdPrice.col)
                .BoxPromptText = "Enter a Value for " & grdPrice.TextMatrix(0, grdPrice.col)
                .BoxDataType = ibxDouble
                .ShowDataTypeDescription = False
                .InputBoxValue "", inval, m
            End With
            If m <> vbCancel Then
                If grdPrice.row < grdPrice.rowsel Then
                    For i = grdPrice.row To grdPrice.rowsel
                        grdPrice.TextMatrix(i, grdPrice.col) = Format(inval, PriceFmt)
                    Next i
                Else
                    For i = grdPrice.row To grdPrice.rowsel Step -1
                        grdPrice.TextMatrix(i, grdPrice.col) = Format(inval, PriceFmt)
                    Next i
                End If
                Call enableCntrl(0)
            End If
        End If
    End Select
        
End Sub

Private Sub enableCntrl(ByVal enableOn As Integer)
Dim i As Integer

    If enableOn Then
        'enable combos
        cmbSup.enabled = True
        cmbGuest.enabled = True
        cmb1.enabled = True
        cmb2.enabled = True
        cmbM.enabled = True
        cmbCur.enabled = True
        
        For i = 0 To optSort.count - 1
            optSort(i).enabled = True
        Next i
        
        btnSel(0).enabled = False
        flemnu(0).enabled = False
    Else
        cmbSup.enabled = False
        cmbGuest.enabled = False
        cmb1.enabled = False
        cmb2.enabled = False
        cmbM.enabled = False
        cmbCur.enabled = False
        
        For i = 0 To optSort.count - 1
            optSort(i).enabled = False
        Next i
        
        btnSel(0).enabled = True
        flemnu(0).enabled = True
    End If
    
End Sub



Private Sub promnu_Click(Index As Integer)
Dim txtSQL$
Dim sale_code$
Dim cib     As New clsInputBox
Dim m       As VbMsgBoxResult

    Select Case Index
    Case 0: ' create new promotion
        LoadVBForm frmPromotion
        frmPromotion.Tag = Me.Tag
        frmPromotion.Show vbModal
    Case 1: ' use existing promotion
        With cib
            .BoxCaption = "Existing Promotion"
            .BoxPromptText = "Please Enter the Promotion Code."
            .BoxDataType = ibxText
            .ConvertUppercase = True
            .ShowDataTypeDescription = False
            .InputBoxValue "", sale_code$, m
        End With
        If m <> vbCancel Then
            If Len(sale_code$) > 0 Then
                txtSQL = "SELECT sale_code FROM promotion WHERE promo_type = 3 AND sale_code = '" & Trim$(sale_code) & "'"
                If ATTEMPT(0, QUERY, txtSQL, False) <= 0 Then
                    MsgBox "[" & sale_code & "] is not a valid promotion.", vbInformation, GetAppTitle
                    Exit Sub
                End If
                cmbSale.AddItem Trim$(sale_code)
                cmbSale.ListIndex = cmbSale.ListCount - 1
                Call loadPrices
            End If
        End If
    End Select
    
End Sub

Private Sub rndmnu_Click(Index As Integer)
Dim iDig As Integer
Dim inum As Currency
Dim rcom$
Dim i As Integer
Dim cib     As New clsInputBox
Dim m       As VbMsgBoxResult


    If grdPrice.col >= 7 And grdPrice.col <> 12 Then
        Select Case Index
        Case 0: 'round up
            If IsNumeric(grdPrice.Text) Then
                With cib
                    .Initialise
                    .BoxCaption = "Round To"
                    .BoxPromptText = "Please insert number you want to round UP to the nearest [1 - 10]"
                    .BoxDataType = ibxInteger
                    .NumericMax = 10
                    .NumericMin = 1
                    .UseNumericRange = True
                    .ShowDataTypeDescription = False
                    .InputBoxValue "", iDig, m
                End With
                If m <> vbCancel Then
                    If grdPrice.rowsel = grdPrice.row And grdPrice.ColSel = grdPrice.col Then
                        inum = Round((grdPrice.TextMatrix(grdPrice.row, grdPrice.col) + 0.4), 0)
                        grdPrice.TextMatrix(grdPrice.row, grdPrice.col) = Format(roundingUP(inum, iDig), "0.00")
                    Else
                        If grdPrice.row < grdPrice.rowsel Then
                            For i = grdPrice.row To grdPrice.rowsel
                                inum = Round((grdPrice.TextMatrix(i, grdPrice.col) + 0.4), 0)
                                grdPrice.TextMatrix(i, grdPrice.col) = Format(roundingUP(inum, iDig), "0.00")
                            Next i
                        Else
                            For i = grdPrice.rowsel To grdPrice.row Step -1
                                inum = Round((grdPrice.TextMatrix(i, grdPrice.col) + 0.4), 0)
                                grdPrice.TextMatrix(i, grdPrice.col) = Format(roundingUP(inum, iDig), "0.00")
                            Next i
                        End If
                    End If
                End If
            End If
        Case 1: 'round to nearest
            If IsNumeric(grdPrice.Text) Then
                With cib
                    .Initialise
                    .BoxCaption = "Round To"
                    .BoxPromptText = "Please insert number you want to round to the nearest [1 - 10]"
                    .BoxDataType = ibxInteger
                    .NumericMax = 10
                    .NumericMin = 1
                    .UseNumericRange = True
                    .ShowDataTypeDescription = False
                    .InputBoxValue "", iDig, m
                End With
                If m <> vbCancel Then
                    If grdPrice.rowsel = grdPrice.row And grdPrice.ColSel = grdPrice.col Then
                        inum = Round(grdPrice.TextMatrix(grdPrice.row, grdPrice.col), 0)
                        grdPrice.TextMatrix(grdPrice.row, grdPrice.col) = Format(Rounding(inum, iDig), "0.00")
                    Else
                        If grdPrice.row < grdPrice.rowsel Then
                            For i = grdPrice.row To grdPrice.rowsel
                                inum = Round(grdPrice.TextMatrix(i, grdPrice.col), 0)
                                grdPrice.TextMatrix(i, grdPrice.col) = Format(Rounding(inum, iDig), "0.00")
                            Next i
                        Else
                            For i = grdPrice.rowsel To grdPrice.row Step -1
                                inum = Round(grdPrice.TextMatrix(i, grdPrice.col), 0)
                                grdPrice.TextMatrix(i, grdPrice.col) = Format(Rounding(inum, iDig), "0.00")
                            Next i
                        End If
                    End If
                End If
            End If
        Case 2: 'round to nearest dollar
            If IsNumeric(grdPrice.Text) Then
                If grdPrice.rowsel = grdPrice.row And grdPrice.ColSel = grdPrice.col Then
                    grdPrice.TextMatrix(grdPrice.row, grdPrice.col) = Format(Round(grdPrice.TextMatrix(grdPrice.row, grdPrice.col), 0), "0.00")
                Else
                    If grdPrice.row < grdPrice.rowsel Then
                        For i = grdPrice.row To grdPrice.rowsel
                            grdPrice.TextMatrix(i, grdPrice.col) = Format(Round(grdPrice.TextMatrix(i, grdPrice.col), 0), "0.00")
                        Next i
                    Else
                        For i = grdPrice.rowsel To grdPrice.row Step -1
                            grdPrice.TextMatrix(i, grdPrice.col) = Format(Round(grdPrice.TextMatrix(i, grdPrice.col), 0), "0.00")
                        Next i
                    End If
                End If
            End If
        End Select
    End If
    flemnu(0).enabled = True
    btnSel(0).enabled = True
End Sub
