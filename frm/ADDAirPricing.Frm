VERSION 5.00
Begin VB.Form frmAddAirPricing 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Price Entry Description"
   ClientHeight    =   3405
   ClientLeft      =   2925
   ClientTop       =   2370
   ClientWidth     =   4605
   ForeColor       =   &H80000008&
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   3405
   ScaleWidth      =   4605
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox cmbPriceEntry 
      Height          =   315
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   14
      Top             =   600
      Width           =   3015
   End
   Begin VB.CheckBox chkIsDefault 
      Height          =   255
      Left            =   1440
      TabIndex        =   13
      Top             =   2520
      Width           =   375
   End
   Begin VB.TextBox txtCostCalcRate 
      Height          =   375
      Left            =   1440
      MaxLength       =   4
      TabIndex        =   12
      Top             =   2040
      Width           =   735
   End
   Begin VB.TextBox txtPriceCalcRate 
      Height          =   375
      Left            =   1440
      MaxLength       =   4
      TabIndex        =   11
      Top             =   1560
      Width           =   735
   End
   Begin VB.TextBox txtPriceEntryCode 
      Height          =   375
      Left            =   1440
      TabIndex        =   10
      Top             =   1080
      Width           =   3015
   End
   Begin VB.CommandButton btnCan 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3360
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   2880
      Width           =   1095
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "Save"
      Height          =   375
      Left            =   2160
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   2880
      Width           =   1095
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      Height          =   345
      Index           =   1
      Left            =   120
      MaxLength       =   50
      TabIndex        =   0
      Top             =   2880
      Visible         =   0   'False
      Width           =   2625
   End
   Begin VB.TextBox txtAirLineCode 
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      Height          =   375
      Left            =   1440
      TabIndex        =   2
      Top             =   120
      Width           =   585
   End
   Begin VB.Label Label4 
      Alignment       =   1  'Right Justify
      Caption         =   "Set as Default:"
      Height          =   375
      Left            =   120
      TabIndex        =   9
      Top             =   2520
      Width           =   1095
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      Caption         =   "Cost Calc Rate:"
      Height          =   375
      Left            =   -120
      TabIndex        =   8
      Top             =   2120
      Width           =   1335
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      Caption         =   "Price Calc Rate:"
      Height          =   375
      Left            =   -120
      TabIndex        =   7
      Top             =   1640
      Width           =   1335
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Price Entry:"
      Height          =   255
      Left            =   120
      TabIndex        =   6
      Top             =   680
      Width           =   1095
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      Caption         =   "Airline Code:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   1
      Top             =   200
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      Caption         =   "Price Entry Code:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   0
      TabIndex        =   3
      Top             =   1160
      Width           =   1335
   End
End
Attribute VB_Name = "frmAddAirPricing"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' KT 13/9/2017 APP-5518 - Create an Airline Supplier Price Entry in Odyssey Admin
' KT 22/9/2017 APP-5676 - Change the price entry field to dropdownlist
' KT 5/10/2017 APP-5710 - Modify exciting Price Calc Rate not saving

Option Explicit ' Force variable declaration.

Private Sub btnCan_Click()
    Unload Me
End Sub
Private Sub btnOK_Click()
    Dim i                   As Integer
    Dim x                   As Integer
    Dim txtSQL              As String
    Dim typ                 As String

    If Trim$(txtPriceEntryCode.Text) = "" Then
        Call MsgBox("Enter Price Entry code", vbExclamation, GetAppTitle)
        txtPriceEntryCode.SetFocus
        Exit Sub
    End If

    If Trim$(cmbPriceEntry.Text) = "" Then
        Call MsgBox("Enter Price Entry", vbExclamation, GetAppTitle)
        cmbPriceEntry.SetFocus
        Exit Sub
    End If

    ' If the user is setting the current Price Entry Code to be the default, check one does not already exists
    If chkIsDefault.Value = 1 Then
        txtSQL = "select * from airline_price_entry where airline_code = '" & Trim(Me.Tag) & "' and Is_Default = 1 and Price_entry_code <> '" & Trim(txtPriceEntryCode.Text) & "'"
        If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
            Call MsgBox("There is already a default set for Airline Code " & Trim(Me.Tag) & ", it is on " & Trim(RECSET(0)("price_entry_code")), vbExclamation, GetAppTitle)
            chkIsDefault = 0
            Exit Sub
        End If
    End If

    If Val(txtPriceCalcRate.Text) > 1.99 Or Val(txtPriceCalcRate.Text) < 0.01 Then
        txtPriceCalcRate_LostFocus
        Exit Sub
    End If
    
    If Val(txtCostCalcRate.Text) > 1.99 Or Val(txtCostCalcRate.Text) < 0.01 Then
        txtCostCalcRate_LostFocus
        Exit Sub
    End If

    If gMODIFY Then
        'gMODIFY records
        txtSQL = "update airline_price_entry set price_calc_rate = " & Val(txtPriceCalcRate.Text) & ", cost_calc_rate = " & Val(txtCostCalcRate.Text) & ", Is_Default = " & chkIsDefault.Value & "  where airline_code = '" & Trim(Me.Tag) & "' and price_entry_code = '" & Trim(txtPriceEntryCode) & "' and Price_entry = '" & Trim(cmbPriceEntry.Text) & "'"
    Else
        'add new record, Check if it exists first
        x = 0
        For i = 1 To frmAirPricing.grdAirPricing.Rows - 2
            If Trim(txtPriceEntryCode) = frmAirPricing.grdAirPricing.TextMatrix(i, 0) Then x = x + 1
        Next i
        If x > 0 Then
            Call MsgBox("Price Entry Code already exists, it must be unique", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        'add new records from grid, Check if it exists first
        txtSQL = "select * from airline_price_entry where airline_code = '" & Trim(Me.Tag) & "' and price_entry_code = '" & Trim(txtPriceEntryCode) & "' and price_entry = '" & Trim(cmbPriceEntry.Text) & "'"
        If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
            Call MsgBox("Price Entry combination already exists   ", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        ' Not there so we can add it
        txtSQL = "insert into airline_price_entry (airline_code, price_entry_code, price_entry, price_calc_rate, cost_calc_rate, Is_Default) values ('" & Trim(Me.Tag) & "', '" & Trim(txtPriceEntryCode.Text) & "','" & Trim(cmbPriceEntry.Text) & "', " & Val(txtPriceCalcRate.Text) & ", " & Val(txtCostCalcRate.Text) & ", " & chkIsDefault.Value & ")"
    End If

    If ATTEMPT(0, TRANSACTION, txtSQL, False) >= 0 Then
        gCHANGE = True
        Unload Me
    End If

End Sub

Private Sub cmbPriceEntry_Click()

    ' APP-5710 Start
    If Not gMODIFY Then
        txtPriceEntryCode = Trim(txtAirLineCode) & "*" & Trim(cmbPriceEntry.Text)
    End If
    ' APP-5710 End
    
End Sub

Private Sub cmbPriceEntry_LostFocus()

    cmbPriceEntry_Click
    
End Sub

Private Sub Form_Activate()

Dim txtSQL$
Dim i   As Integer

    txtAirLineCode.Text = Me.Tag
  
    ' Load the record
    If gMODIFY Then
        txtSQL = "select * from airline_price_entry where airline_code = '" & Trim(Me.Tag) & "' and price_entry_code = '" & Trim(txtPriceEntryCode) & "' "
        If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
            For i = 0 To cmbPriceEntry.ListCount - 1
                cmbPriceEntry.ListIndex = i
                If Trim(cmbPriceEntry.Text) = Trim(RECSET(0)("price_entry")) Then
                    Exit For
                End If
            Next i
             txtPriceCalcRate.Text = RECSET(0)("price_calc_rate")
             txtCostCalcRate.Text = RECSET(0)("cost_calc_rate")
             chkIsDefault.Value = IIf(RECSET(0)("Is_Default") = True, 1, 0)
            Exit Sub
        End If
    Else
        txtPriceEntryCode.Text = ""
        cmbPriceEntry.ListIndex = 0
        txtPriceCalcRate.Text = "0"
        txtCostCalcRate.Text = "0"
        chkIsDefault.Value = 0
    End If
    
End Sub

Private Sub Form_Load()

Dim txtSQL$
Dim i   As Integer

    txtAirLineCode.enabled = False

    If gMODIFY Then
        txtPriceEntryCode.enabled = False
        cmbPriceEntry.enabled = False
    Else
        txtPriceEntryCode.enabled = True
    End If
    
    txtSQL$ = "select distinct 0,Price_Entry from airline_price_entry order by Price_entry"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        Call LoadBox(cmbPriceEntry, txtSQL$, 0)
    End If
    
End Sub

Private Sub txtCostCalcRate_KeyPress(KeyAscii As Integer)
    'Allow Backspace & delete keys
    If KeyAscii = 8 Or KeyAscii = 127 Then
        Exit Sub
    End If
    'Only allow characters 0 thru 9 and .
    If (KeyAscii > 47 And KeyAscii < 58) Or KeyAscii = 46 Then
    Else
        KeyAscii = 0
        Exit Sub
    End If
End Sub

Private Sub txtCostCalcRate_LostFocus()

    If Val(txtCostCalcRate.Text) > 1.99 Or Val(txtCostCalcRate.Text) < 0.01 Then
        Call MsgBox("The value of Cost Calc Rate must be between 0.01 and 1.99", vbExclamation, GetAppTitle)
    End If
End Sub

Private Sub txtPriceCalcRate_KeyPress(KeyAscii As Integer)
    'Allow Backspace & delete keys
    If KeyAscii = 8 Or KeyAscii = 127 Then
        Exit Sub
    End If
    'Only allow characters 0 thru 9 and .
    If (KeyAscii > 47 And KeyAscii < 58) Or KeyAscii = 46 Then
    Else
        KeyAscii = 0
        Exit Sub
    End If
End Sub

Private Sub txtPriceCalcRate_LostFocus()

    If Val(txtPriceCalcRate.Text) > 1.99 Or Val(txtPriceCalcRate.Text) < 0.01 Then
        Call MsgBox("The value of Price Calc Rate must be between 0.01 and 1.99", vbExclamation, GetAppTitle)
    End If
End Sub
