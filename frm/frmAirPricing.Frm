VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmAirPricing 
   BackColor       =   &H80000004&
   Caption         =   "Price Entry Codes"
   ClientHeight    =   6555
   ClientLeft      =   1740
   ClientTop       =   1485
   ClientWidth     =   7035
   ForeColor       =   &H80000008&
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   6555
   ScaleWidth      =   7035
   Begin VB.CommandButton btnsel 
      Caption         =   "Delete"
      Height          =   375
      Index           =   4
      Left            =   4440
      TabIndex        =   5
      Top             =   5880
      Width           =   975
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Print"
      Height          =   375
      Index           =   1
      Left            =   3000
      TabIndex        =   4
      Top             =   5880
      Width           =   975
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Close"
      Height          =   375
      Index           =   3
      Left            =   5880
      TabIndex        =   3
      Top             =   5880
      Width           =   975
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Add"
      Height          =   375
      Index           =   0
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   5880
      Width           =   975
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Modify"
      Height          =   375
      Index           =   2
      Left            =   1560
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   5880
      Width           =   975
   End
   Begin MSFlexGridLib.MSFlexGrid grdAirPricing 
      Height          =   5535
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   6855
      _ExtentX        =   12091
      _ExtentY        =   9763
      _Version        =   393216
      Cols            =   4
      FixedCols       =   0
      AllowUserResizing=   1
   End
End
Attribute VB_Name = "frmAirPricing"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

' KT 13/9/2017 APP-5518 - Create an Airline Supplier Price Entry in Odyssey Admin
Option Explicit

Private Sub btnsel_Click(Index As Integer)
    Call edtmnu_Click(Index)
End Sub


Private Sub edtmnu_Click(Index As Integer)
Dim i   As Integer
Dim x   As String
Dim s As String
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


Dim txtSQL$

    Select Case Index
    Case 0:   'add row
        
        gMODIFY = False
        LoadVBForm frmAddAirPricing
        frmAddAirPricing.Caption = "Add " & frmAddAirPricing.Caption
        frmAddAirPricing.Tag = Me.Tag
        frmAddAirPricing.txtPriceEntryCode = grdAirPricing.Text
        gCHANGE = False
        frmAddAirPricing.Show vbModal
    Case 1:   'Print
        rptTitle = "Airline Supplier Price Entry"
        rptName = gRPTDIR & "AirlineSupplierPriceEntry.rpt"
        ReDim param(1)
        param(1) = Me.Tag
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    
    Case 2:   'gMODIFY row
        grdAirPricing.row = grdAirPricing.rowsel
        grdAirPricing.col = 0
        If Len(Trim$(grdAirPricing.Text)) < 1 Then Exit Sub

        gMODIFY = True
        
        frmAddAirPricing.Caption = "Modify " & frmAddAirPricing.Caption
        grdAirPricing.col = 0
        frmAddAirPricing.txtPriceEntryCode = grdAirPricing.Text
        frmAddAirPricing.Tag = Me.Tag

        frmAddAirPricing.Show vbModal  'modal
    Case 3:   ' Close
        Unload Me
    Case 4:   ' Delete
        If MsgBox("Are you sure you want to delete Price Entry Code " & Trim(grdAirPricing.Text) & "?", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        Else
            txtSQL$ = "DELETE FROM airline_price_entry WHERE price_entry_code = '" & Trim(grdAirPricing.Text) & "'"
            If ATTEMPT(0, TRANSACTION, txtSQL, False) > 0 Then
                Form_Activate
            Else
                MsgBox "Error deleting " & Trim(grdAirPricing.Text), vbCritical, GetAppTitle
            End If
        End If
        
    End Select

End Sub

Private Sub Form_Activate()

Dim txtSQL$

    grdAirPricing.clear
    grdAirPricing.Rows = 2
    grdAirPricing.TextMatrix(0, 0) = "Price Entry Code"
    grdAirPricing.ColWidth(0) = 2800
    grdAirPricing.TextMatrix(0, 1) = "Price Calc Rate"
    grdAirPricing.ColWidth(1) = 1300
    grdAirPricing.TextMatrix(0, 2) = "Cost Calc Rate"
    grdAirPricing.ColWidth(2) = 1300
    grdAirPricing.TextMatrix(0, 3) = "Default"
    grdAirPricing.ColWidth(3) = 800
    
    txtSQL$ = "select price_entry_code, price_calc_rate, cost_calc_rate, Is_Default from airline_price_entry where airline_code = '" & Trim(frmAddSup.txtItem(39).Text) & "' order by price_entry_code"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        Do Until RECSET(0).EOF
            grdAirPricing.TextMatrix(grdAirPricing.Rows - 1, 0) = RECSET(0)("price_entry_code")
            grdAirPricing.TextMatrix(grdAirPricing.Rows - 1, 1) = RECSET(0)("Price_calc_rate")
            grdAirPricing.TextMatrix(grdAirPricing.Rows - 1, 2) = RECSET(0)("Cost_calc_rate")
            grdAirPricing.TextMatrix(grdAirPricing.Rows - 1, 3) = IIf(RECSET(0)("Is_Default") = True, "Y", "")
            grdAirPricing.AddItem ""
            RECSET(0).MoveNext
        Loop
    End If
    
End Sub


Private Sub Form_Load()

Dim txtSQL$

    btnsel(4).enabled = False
    txtSQL$ = "select secure_code from users where usr_id = '" & Trim(secLogonName) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        If RECSET(0)("secure_code") = "ISYS" Then
            btnsel(4).enabled = True
        End If
    End If

End Sub
