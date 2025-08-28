VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmConImprt 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Import Contracts"
   ClientHeight    =   4815
   ClientLeft      =   2985
   ClientTop       =   1695
   ClientWidth     =   7800
   ClipControls    =   0   'False
   ForeColor       =   &H80000008&
   Icon            =   "frmConImprt.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   4815
   ScaleWidth      =   7800
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Tag             =   "Company"
   Begin VB.Frame fra 
      BorderStyle     =   0  'None
      Height          =   4095
      Index           =   2
      Left            =   0
      TabIndex        =   22
      Top             =   0
      Width           =   7815
      Begin VB.Frame fraAir 
         Caption         =   "Select the Contract Source Format"
         Height          =   855
         Left            =   1560
         TabIndex        =   24
         Top             =   1680
         Width           =   4455
         Begin VB.OptionButton optAir 
            Caption         =   "Scheduled Air"
            Height          =   255
            Index           =   0
            Left            =   360
            TabIndex        =   25
            Top             =   360
            Value           =   -1  'True
            Width           =   1695
         End
         Begin VB.OptionButton optAir 
            Caption         =   "Charter Air"
            Height          =   255
            Index           =   1
            Left            =   2400
            TabIndex        =   26
            Top             =   360
            Width           =   1695
         End
      End
      Begin VB.Label lbl 
         Caption         =   "Import Wizard Complete"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Index           =   6
         Left            =   1560
         TabIndex        =   27
         Top             =   480
         Width           =   5415
      End
      Begin VB.Label lbl 
         Caption         =   "Click Finish to begin importing prices. "
         Height          =   495
         Index           =   5
         Left            =   1560
         TabIndex        =   23
         Top             =   1080
         Width           =   5415
      End
   End
   Begin VB.Frame fra 
      BorderStyle     =   0  'None
      Caption         =   "Select Contracts for Exporting"
      Height          =   4095
      Index           =   1
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   7695
      Begin VB.Frame fraCon 
         Caption         =   "Search for Contracts by"
         Height          =   1095
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Width           =   7335
         Begin VB.ComboBox cmbType 
            Height          =   315
            Left            =   3600
            Style           =   2  'Dropdown List
            TabIndex        =   13
            Top             =   600
            Width           =   3375
         End
         Begin VB.ComboBox cmbCity 
            Height          =   315
            Left            =   360
            TabIndex        =   11
            Text            =   "cmbCity"
            Top             =   600
            Width           =   3015
         End
         Begin VB.OptionButton optCon 
            Caption         =   "Contract ID"
            Height          =   255
            Index           =   0
            Left            =   360
            TabIndex        =   9
            Top             =   240
            Value           =   -1  'True
            Width           =   1335
         End
         Begin VB.OptionButton optCon 
            Caption         =   "City"
            Height          =   255
            Index           =   1
            Left            =   1800
            TabIndex        =   10
            Top             =   240
            Width           =   1335
         End
         Begin VB.Label lbl 
            Caption         =   "Select a Contract Type:"
            Height          =   255
            Index           =   7
            Left            =   3600
            TabIndex        =   12
            Top             =   240
            Width           =   1695
         End
      End
      Begin MSFlexGridLib.MSFlexGrid grdAll 
         Height          =   1815
         Left            =   480
         TabIndex        =   15
         Tag             =   "0"
         Top             =   1800
         Width           =   6615
         _ExtentX        =   11668
         _ExtentY        =   3201
         _Version        =   393216
         Cols            =   3
         SelectionMode   =   1
         AllowUserResizing=   3
      End
      Begin VB.Label lbl 
         Caption         =   "Available Contracts:"
         Height          =   255
         Index           =   2
         Left            =   480
         TabIndex        =   14
         Top             =   1560
         Width           =   3015
      End
   End
   Begin VB.Frame fra 
      BorderStyle     =   0  'None
      Height          =   4095
      Index           =   0
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   7695
      Begin MSComDlg.CommonDialog CMD1 
         Left            =   6240
         Top             =   2160
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
      Begin VB.Frame Frame1 
         Caption         =   "Data Source"
         Height          =   1095
         Left            =   1560
         TabIndex        =   3
         Top             =   1680
         Width           =   4455
         Begin VB.CommandButton btnSearch 
            Caption         =   "..."
            Height          =   255
            Left            =   3840
            TabIndex        =   6
            Top             =   480
            Width           =   375
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   1
            Left            =   360
            TabIndex        =   5
            Top             =   480
            Width           =   3375
         End
         Begin VB.Label lbl 
            Caption         =   "Select a File"
            Height          =   255
            Index           =   12
            Left            =   360
            TabIndex        =   4
            Top             =   240
            Width           =   2535
         End
      End
      Begin VB.Label lbl 
         Caption         =   "This wizard helps you import contract prices from an outside data source."
         Height          =   495
         Index           =   4
         Left            =   1560
         TabIndex        =   2
         Top             =   1200
         Width           =   5415
      End
      Begin VB.Label lbl 
         Caption         =   "Welcome to the Contract Import Wizard"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Index           =   3
         Left            =   1560
         TabIndex        =   1
         Top             =   480
         Width           =   5415
      End
   End
   Begin VB.PictureBox picNav 
      Align           =   2  'Align Bottom
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   570
      Left            =   0
      ScaleHeight     =   570
      ScaleWidth      =   7800
      TabIndex        =   16
      Top             =   4245
      Width           =   7800
      Begin VB.CommandButton cmdNav 
         Caption         =   "&Finish"
         Height          =   312
         Index           =   4
         Left            =   6000
         MaskColor       =   &H00000000&
         TabIndex        =   21
         Tag             =   "104"
         Top             =   120
         Width           =   1092
      End
      Begin VB.CommandButton cmdNav 
         Caption         =   "&Next >"
         Height          =   312
         Index           =   3
         Left            =   4545
         MaskColor       =   &H00000000&
         TabIndex        =   20
         Tag             =   "103"
         Top             =   120
         Width           =   1092
      End
      Begin VB.CommandButton cmdNav 
         Caption         =   "< &Back"
         Height          =   312
         Index           =   2
         Left            =   3435
         MaskColor       =   &H00000000&
         TabIndex        =   19
         Tag             =   "102"
         Top             =   120
         Width           =   1092
      End
      Begin VB.CommandButton cmdNav 
         Cancel          =   -1  'True
         Caption         =   "Cancel"
         Height          =   312
         Index           =   1
         Left            =   2250
         MaskColor       =   &H00000000&
         TabIndex        =   18
         Tag             =   "101"
         Top             =   120
         Width           =   1092
      End
      Begin VB.CommandButton cmdNav 
         Caption         =   "Help"
         Height          =   312
         Index           =   0
         Left            =   108
         MaskColor       =   &H00000000&
         TabIndex        =   17
         Tag             =   "100"
         Top             =   120
         Width           =   1092
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00808080&
         Index           =   3
         X1              =   0
         X2              =   7800
         Y1              =   0
         Y2              =   0
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00FFFFFF&
         Index           =   2
         X1              =   0
         X2              =   7800
         Y1              =   30
         Y2              =   30
      End
   End
End
Attribute VB_Name = "frmConImprt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Integer
Dim step_no As Integer

Const totSteps As Integer = 3

Dim txtStep(totSteps) As String

Private Sub btnSearch_Click()

    CMD1.Filename = ""
    CMD1.DialogTitle = "Import"
    CMD1.InitDir = "C:\"
    CMD1.Filter = "Excel Workbook (*.xls)|*.xls|All Files (*.*)|*.*"
    CMD1.ShowOpen
    'frmFileSel.Show vbModal
    If Len(CMD1.Filename) > 0 Then
        txtItem(1).Text = CMD1.Filename
    End If
    
End Sub

Private Sub cmbCity_Click()

    Call loadContracts
    
End Sub

Private Sub cmbCity_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        Call loadCities(cmbCity.Text)
    End If
    
End Sub

Private Sub cmbCity_LostFocus()

    If cmbCity.ListIndex < 0 Then
        Call loadCities(cmbCity.Text)
    End If
    
End Sub


Private Sub cmdNav_Click(Index As Integer)

    Select Case Index
    Case 0:     'Help
        'Add help
    
    Case 1:     'Cancel
        Unload Me
        
    Case 2:
        step_no = step_no - 1
        Call SetStep
        
    Case 3:     'Next
        If step_no < totSteps - 1 Then
            step_no = step_no + 1
        End If
        Call SetStep
        
    Case 4:     'Finish
        If grdAll.RowData(grdAll.row) <= 0 Then
            Call MsgBox("Please Select a Contract.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
                
        If Len(Trim$(txtItem(1).Text)) <= 0 Then
            Call MsgBox("Please enter a Source File.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
            
        If cmbType.ItemData(cmbType.ListIndex) <> 9 Then
            Call MsgBox("Import is Currently only available for Air Contracts.  Contact your Systems Administrator for more details", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        
        Call ImportAirExcl
        LoadVBForm frmConfirm
        frmConfirm.Caption = "Export Contracts"
        frmConfirm.lblConfirm.Caption = "You have sucessfully exported your contracts."
        frmConfirm.Show vbModal
        
        Unload Me
    
    End Select
    
End Sub

Private Sub Form_Activate()
Dim txtSQL$

    If grdAll.Tag > 0 Then
        Call CLEARGrid(grdAll, "ID" & vbTab & "Contract")
    
        txtSQL$ = "SELECT contract_id, contract_id AS ID, description FROM contract WHERE contract_id = " & grdAll.Tag & " ORDER BY description"
        Call LoadGrid(grdAll, txtSQL$, "ID" & vbTab & "Contract")
    End If
    
End Sub

Private Sub Form_Load()
Dim txtSQL$

    Loading = True
    
    txtStep(0) = "Step 1 - Select a Data Source"
    txtStep(1) = "Step 2 - Select a Contract for Import"
    txtStep(2) = "Step 3 - Confirm Import"

    grdAll.ColWidth(0) = 0
    grdAll.ColWidth(1) = 750
    grdAll.TextArray(1) = "ID"
    grdAll.ColWidth(2) = 3000
    grdAll.TextArray(2) = "Contract"
    
    step_no = 0
    Call SetStep
    
    txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'CONTRACT TYPE' AND id NOT IN (0, 3, 6, 9, 11) ORDER BY description"
    Call LoadBox(cmbType, txtSQL$, 0)
    
    cmbCity.Text = ""
    Loading = False
                
End Sub

Private Sub loadCities(txtCty$)
Dim txtSQL$

    If optCon(0).Value = True Then
        loadContracts
    Else
        txtSQL$ = "SELECT city_id, city_name FROM city_view WHERE city_name LIKE '" & FixQuote(txtCty) & "%' ORDER BY city_name"
        Call LoadBox(cmbCity, txtSQL$, 0)
    End If
    
End Sub

Private Sub loadContracts()
Dim txtSQL$
Dim rcds&

    If optCon(0).Value = True Then
        Call CLEARGrid(grdAll, "ID" & vbTab & "Contract")
    
        txtSQL$ = "SELECT contract_id, contract_id AS ID, description FROM contract WHERE contract_id = " & cmbCity.Text & " ORDER BY description"
        Call LoadGrid(grdAll, txtSQL$, "ID" & vbTab & "Contract")
    Else
        If cmbCity.ListIndex > -1 Then
            Call CLEARGrid(grdAll, "ID" & vbTab & "Contract")
        
            txtSQL$ = "SELECT contract_id, contract_id AS ID, description FROM contract WHERE supplier_code = " & cmbType.ItemData(cmbType.ListIndex) & " AND city_id = " & cmbCity.ItemData(cmbCity.ListIndex) & " ORDER BY description"
            Call LoadGrid(grdAll, txtSQL$, "ID" & vbTab & "Contract")
        End If
    End If
    
End Sub

Private Sub ImportAirExcl()
Dim txtSQL$, txtsql1$, txtSQL2$, lastZone$
Dim fmtObj As Object
Dim i As Integer
Dim j As Integer
Dim zone As Integer
Dim pcnt As Single
Dim lastDest As Index
Dim lastCar As Integer
Dim lastRule As Integer
Dim lastClass As String
Dim lastFlight As String

    On Error GoTo imptError
 
    Set fmtObj = CreateObject("excel.application")
    'Set fmtObj = GetObject("", "excel.application")
    fmtObj.Workbooks.Open (txtItem(1).Text)
    
    'Set fmtObj = GetObject(txtItem(1).Text, "excel.application")
    
    gDB.BeginTrans
    
    'Delete existing records for contract
    txtSQL$ = "DELETE FROM con_air WHERE contract_id = " & grdAll.RowData(grdAll.row)
    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
        gDB.RollbackTrans
        fmtObj.Close
        Set fmtObj = Nothing
        Exit Sub
    End If
    
    'Save con_air worksheet
    i = 4
    zone = 0
    lastZone = ""
    lastDest = 0
    lastCar = 0
    lastRule = 0
    lastClass = ""
    lastFlight = ""
    
    Do Until Len(Trim$(fmtObj.Worksheets("con_air").Cells(i, 1).Value)) <= 0
        txtSQL$ = "INSERT INTO con_air (contract_id, dest_id, supplier_id, zone_id, start_date, dep_time, end_date, arr_time, class, flight_no, rule_id, spcl, sec, stop, tax, based, min_config, max_config, over_sat, adv_pur, complete_by, ow_fare, routing, allotment_id, days_of_week, voucher, open_jaw, avail_type) VALUES (" & grdAll.RowData(grdAll.row)
        For j = 1 To 27
            Select Case j
            Case 1:     'Destination
                txtsql1$ = "SELECT airport_id FROM airport WHERE air_code = '" & Trim$(fmtObj.Worksheets("con_air").Cells(i, j).Value) & "'"
                If ATTEMPT(0, QUERY, txtsql1$, False) > 0 Then
                    txtSQL$ = txtSQL$ & ", " & RECSET(0)("airport_id")
                Else
                    gDB.RollbackTrans
                    Call MsgBox("Airport [" & Trim$(fmtObj.Worksheets("con_air").Cells(i, j).Value) & "] not found.  Please add this Airport to the Dictionary Items.", vbOKOnly, GetAppTitle)
                    GoTo imptError
                End If
                
            Case 2:     'Carrier
                txtsql1$ = "SELECT supplier_id FROM supplier_air WHERE airline_code = '" & Trim$(fmtObj.Worksheets("con_air").Cells(i, j).Value) & "'"
                If ATTEMPT(0, QUERY, txtsql1$, False) > 0 Then
                    txtSQL$ = txtSQL$ & ", " & RECSET(0)("supplier_id")
                Else
                    gDB.RollbackTrans
                    Call MsgBox("Supplier [" & Trim$(fmtObj.Worksheets("con_air").Cells(i, j).Value) & "] not found.  Please add this Supplier to the Database.", vbOKOnly, GetAppTitle)
                    GoTo imptError
                End If
                
            Case 5, 7, 8, 11, 15, 22, 23, 24:  'Text Values
                txtSQL$ = txtSQL$ & ", '" & Trim$(fmtObj.Worksheets("con_air").Cells(i, j).Value) & "'"
            Case 4, 6, 20:      'Date Values
                If IsDate(Trim$(fmtObj.Worksheets("con_air").Cells(i, j).Value)) Then
                    txtSQL$ = txtSQL$ & ", '" & Trim$(fmtObj.Worksheets("con_air").Cells(i, j).Value) & "'"
                Else
                    txtSQL$ = txtSQL$ & ", ''"
                End If
            Case 12, 13, 14:     'Currency Values
                If Len(Trim$(fmtObj.Worksheets("con_air").Cells(i, j).Value)) > 0 Then
                    txtSQL$ = txtSQL$ & ", CONVERT(money, '" & Trim$(fmtObj.Worksheets("con_air").Cells(i, j).Value) & "')"
                Else
                    txtSQL$ = txtSQL$ & ", 0"
                End If
                
            Case 18, 21, 25, 26:        'Boolean Values
                If Trim$(fmtObj.Worksheets("con_air").Cells(i, j).Value) = "Y" Then
                    txtSQL$ = txtSQL$ & ", 1"
                ElseIf Trim$(fmtObj.Worksheets("con_air").Cells(i, j).Value) = "O" Then
                    txtSQL$ = txtSQL$ & ", 2"
                Else
                    txtSQL$ = txtSQL$ & ", 0"
                End If
                
            Case Else:      'Numeric Values
                If Len(Trim$(fmtObj.Worksheets("con_air").Cells(i, j).Value)) > 0 Then
                    txtSQL$ = txtSQL$ & ", " & Trim$(fmtObj.Worksheets("con_air").Cells(i, j).Value)
                Else
                    txtSQL$ = txtSQL$ & ", 0"
                End If
            End Select
            
        Next j
        txtSQL$ = txtSQL$ & ")"
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            gDB.RollbackTrans
            fmtObj.Close
            Set fmtObj = Nothing
            Exit Sub
        End If

        i = i + 1
    Loop
    
    
    'Save fare worksheet
    i = 4
    Do Until Len(Trim$(fmtObj.Worksheets("fare").Cells(i, 1).Value)) <= 0
        txtSQL$ = "INSERT INTO con_air_fare (contract_id, dest_id, supplier_id, zone_id, start_date, end_date, class, flight_no, spcl, cost, markup, wkend_cost, child, infant, senior, ow_fare, oj_fare, min_comm, max_comm, wkend_def) VALUES (" & grdAll.RowData(grdAll.row)

        For j = 1 To 19
            Select Case j
            Case 1:     'Destination
                txtsql1$ = "SELECT airport_id FROM airport WHERE air_code = '" & Trim$(fmtObj.Worksheets("fare").Cells(i, j).Value) & "'"
                If ATTEMPT(0, QUERY, txtsql1$, False) > 0 Then
                    txtSQL$ = txtSQL$ & ", " & RECSET(0)("airport_id")
                Else
                    gDB.RollbackTrans
                    Call MsgBox("Airport [" & Trim$(fmtObj.Worksheets("fare").Cells(i, j).Value) & "] not found.  Please add this Airport to the Dictionary Items.", vbOKOnly, GetAppTitle)
                    GoTo imptError
                End If
                
            Case 2:     'Carrier
                txtsql1$ = "SELECT supplier_id FROM supplier_air WHERE airline_code = '" & Trim$(fmtObj.Worksheets("fare").Cells(i, j).Value) & "'"
                If ATTEMPT(0, QUERY, txtsql1$, False) > 0 Then
                    txtSQL$ = txtSQL$ & ", " & RECSET(0)("supplier_id")
                End If
                
            Case 6, 7, 8, 19:  'Text Values
                txtSQL$ = txtSQL$ & ", '" & Trim$(fmtObj.Worksheets("fare").Cells(i, j).Value) & "'"
                
            Case 4, 5:      'Date Values
                If IsDate(Trim$(fmtObj.Worksheets("fare").Cells(i, j).Value)) Then
                    txtSQL$ = txtSQL$ & ", '" & Trim$(fmtObj.Worksheets("fare").Cells(i, j).Value) & "'"
                Else
                    txtSQL$ = txtSQL$ & ", ''"
                End If
            
            Case 9:     'Currency Values
                If Len(Trim$(fmtObj.Worksheets("fare").Cells(i, j).Value)) > 0 Then
                    txtSQL$ = txtSQL$ & ", CONVERT(money, '" & Trim$(fmtObj.Worksheets("fare").Cells(i, j).Value) & "')"
                Else
                    txtSQL$ = txtSQL$ & ", 0"
                End If
                
            Case 10, 11, 12, 13, 14, 15, 16, 17, 18:     'Percentage
                If Len(Trim$(fmtObj.Worksheets("fare").Cells(i, j).Value)) > 0 Then
                    If Val(Trim$(fmtObj.Worksheets("fare").Cells(i, j).Value)) > 1 Then
                        pcnt = Val(Trim$(fmtObj.Worksheets("fare").Cells(i, j).Value)) / 100
                    ElseIf Val(Trim$(fmtObj.Worksheets("fare").Cells(i, j).Value)) < 0.01 Then
                        pcnt = Val(Trim$(fmtObj.Worksheets("fare").Cells(i, j).Value)) * 100
                    Else
                        pcnt = Val(Trim$(fmtObj.Worksheets("fare").Cells(i, j).Value))
                    End If
                    txtSQL$ = txtSQL$ & ", " & Format(pcnt, "0.00")
                Else
                    txtSQL$ = txtSQL$ & ", 0"
                End If
                
            Case Else:      'Numeric Values
                If Len(Trim$(fmtObj.Worksheets("fare").Cells(i, j).Value)) > 0 Then
                    txtSQL$ = txtSQL$ & ", " & Trim$(fmtObj.Worksheets("fare").Cells(i, j).Value)
                Else
                    txtSQL$ = txtSQL$ & ", 0"
                End If
            End Select
            
        Next j
        txtSQL$ = txtSQL$ & ")"
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            gDB.RollbackTrans
            GoTo imptError
        End If
        i = i + 1
    Loop
    
    'Save zone worksheet
    i = 4
    Do Until Len(Trim$(fmtObj.Worksheets("zone").Cells(i, 1).Value)) <= 0
        txtSQL$ = "INSERT INTO con_air_zone (contract_id, zone_id, orig_id) VALUES (" & grdAll.RowData(grdAll.row)
        If Len(Trim$(fmtObj.Worksheets("zone").Cells(i, 1).Value)) > 0 Then
            txtSQL$ = txtSQL$ & ", " & Trim$(fmtObj.Worksheets("zone").Cells(i, 1).Value)
        Else
            txtSQL$ = txtSQL$ & ", 0"
        End If
        txtsql1$ = "SELECT airport_id FROM airport WHERE air_code = '" & Trim$(fmtObj.Worksheets("zone").Cells(i, 2).Value) & "'"
        If ATTEMPT(0, QUERY, txtsql1$, False) > 0 Then
            txtSQL$ = txtSQL$ & ", " & RECSET(0)("airport_id")
        Else
            gDB.RollbackTrans
            Call MsgBox("Airport [" & Trim$(fmtObj.Worksheets("zone").Cells(i, 2).Value) & "] not found.  Please add this Airport to the Dictionary Items.", vbOKOnly, GetAppTitle)
            GoTo imptError
        End If
        txtSQL$ = txtSQL$ & ")"
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            gDB.RollbackTrans
            GoTo imptError
        End If
        i = i + 1
    Loop

    
    'Save rule worksheet
    i = 4
    Do Until Len(Trim$(fmtObj.Worksheets("rule").Cells(i, 2).Value)) <= 0
        txtSQL$ = "INSERT INTO con_air_rule (contract_id, rule_id, rule_text) VALUES (" & grdAll.RowData(grdAll.row)
        For j = 1 To 2
            Select Case j
            Case 1: 'Numeric Values
               If Len(Trim$(fmtObj.Worksheets("rule").Cells(i, j).Value)) > 0 Then
                    txtSQL$ = txtSQL$ & ", " & Trim$(fmtObj.Worksheets("rule").Cells(i, j).Value)
               Else
                    txtSQL$ = txtSQL$ & ", 0"
               End If
               
            Case 2: 'Text Values
                txtSQL$ = txtSQL$ & ", '" & FixQuote(Trim$(fmtObj.Worksheets("rule").Cells(i, j).Value)) & "'"
                
            End Select
        Next j
        txtSQL$ = txtSQL$ & ")"
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            gDB.RollbackTrans
            GoTo imptError
        End If
        i = i + 1
    Loop
    'Save addon worksheet
    i = 4
    Do Until Len(Trim$(fmtObj.Worksheets("addon").Cells(i, 1).Value)) <= 0
        txtSQL$ = "INSERT INTO con_air_addon (contract_id, dest_id, orig_id, gate_id, supplier_id, class, rule_id, begin_date, end_date, adult_rate, mkup, child_rate, sec, tax) VALUES (" & grdAll.RowData(grdAll.row)

        For j = 1 To 13
            Select Case j
            Case 1, 2, 3:     'airport_id
                txtsql1$ = "SELECT airport_id FROM airport WHERE air_code = '" & Trim$(fmtObj.Worksheets("addon").Cells(i, j).Value) & "'"
                If ATTEMPT(0, QUERY, txtsql1$, False) > 0 Then
                    txtSQL$ = txtSQL$ & ", " & RECSET(0)("airport_id")
                Else
                    gDB.RollbackTrans
                    Call MsgBox("Airport [" & Trim$(fmtObj.Worksheets("addon").Cells(i, j).Value) & "] not found.  Please add this Airport to the Dictionary Items.", vbOKOnly, GetAppTitle)
                    GoTo imptError
                End If
                
            Case 4:     'Carrier
                txtsql1$ = "SELECT supplier_id FROM supplier_air WHERE airline_code = '" & Trim$(fmtObj.Worksheets("addon").Cells(i, j).Value) & "'"
                If ATTEMPT(0, QUERY, txtsql1$, False) > 0 Then
                    txtSQL$ = txtSQL$ & ", " & RECSET(0)("supplier_id")
                End If
                
            Case 5:  'Text Values
                txtSQL$ = txtSQL$ & ", '" & Trim$(fmtObj.Worksheets("addon").Cells(i, j).Value) & "'"
                
            Case 7, 8:      'Date Values
                If IsDate(Trim$(fmtObj.Worksheets("addon").Cells(i, j).Value)) Then
                    txtSQL$ = txtSQL$ & ", '" & Trim$(fmtObj.Worksheets("addon").Cells(i, j).Value) & "'"
                Else
                    txtSQL$ = txtSQL$ & ", ''"
                End If
            
            Case 9, 12, 13:     'Currency Values
                If Len(Trim$(fmtObj.Worksheets("addon").Cells(i, j).Value)) > 0 Then
                    txtSQL$ = txtSQL$ & ", CONVERT(money, '" & Trim$(fmtObj.Worksheets("addon").Cells(i, j).Value) & "')"
                Else
                    txtSQL$ = txtSQL$ & ", 0"
                End If
                
            Case 10, 11:     'Percentage
                If Len(Trim$(fmtObj.Worksheets("addon").Cells(i, j).Value)) > 0 Then
                    If Val(Trim$(fmtObj.Worksheets("addon").Cells(i, j).Value)) > 1 Then
                        pcnt = Val(Trim$(fmtObj.Worksheets("addon").Cells(i, j).Value)) / 100
                    ElseIf Val(Trim$(fmtObj.Worksheets("fare").Cells(i, j).Value)) < 0.01 Then
                        pcnt = Val(Trim$(fmtObj.Worksheets("addon").Cells(i, j).Value)) * 100
                    Else
                        pcnt = Val(Trim$(fmtObj.Worksheets("addon").Cells(i, j).Value))
                    End If
                    txtSQL$ = txtSQL$ & ", " & Format(pcnt, "0.00")
                Else
                    txtSQL$ = txtSQL$ & ", 0"
                End If
                
            Case Else:      'Numeric Values
                If Len(Trim$(fmtObj.Worksheets("addon").Cells(i, j).Value)) > 0 Then
                    txtSQL$ = txtSQL$ & ", " & Trim$(fmtObj.Worksheets("addon").Cells(i, j).Value)
                Else
                    txtSQL$ = txtSQL$ & ", 0"
                End If
            End Select
            
        Next j
        txtSQL$ = txtSQL$ & ")"
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            gDB.RollbackTrans
            GoTo imptError
        End If
        i = i + 1
    Loop
    gDB.CommitTrans
    
imptError:
    fmtObj.application.Quit
    Set fmtObj = Nothing
    
End Sub

Private Sub SetStep()
Dim i As Integer

    frmConExprt.Caption = txtStep(step_no)
    fra(step_no).enabled = True
    fra(step_no).ZOrder (0)
        
    'Disable other frames
    For i = 0 To step_no - 1
        fra(i).enabled = False
    Next i
    For i = step_no + 1 To totSteps - 1
        fra(i).enabled = False
    Next i
    
    If step_no = 0 Then
        cmdNav(2).enabled = False
    Else
        cmdNav(2).enabled = True
    End If
    
    If step_no = totSteps - 1 Then
        cmdNav(3).enabled = False
    Else
        cmdNav(3).enabled = True
    End If
        
End Sub

