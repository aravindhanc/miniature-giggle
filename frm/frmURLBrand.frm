VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmURLBrand 
   Caption         =   "Assign Brands for Extranet URLs"
   ClientHeight    =   4470
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5820
   LinkTopic       =   "Form1"
   ScaleHeight     =   4470
   ScaleWidth      =   5820
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnSel 
      Caption         =   "Remove"
      Height          =   315
      Index           =   1
      Left            =   4200
      TabIndex        =   7
      Top             =   840
      Width           =   735
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Close"
      Height          =   375
      Left            =   4680
      TabIndex        =   6
      Top             =   4080
      Width           =   1095
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid grdURL 
      Height          =   2655
      Left            =   120
      TabIndex        =   5
      Top             =   1320
      Width           =   5535
      _ExtentX        =   9763
      _ExtentY        =   4683
      _Version        =   393216
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.CommandButton btnSel 
      Caption         =   "Add"
      Height          =   315
      Index           =   0
      Left            =   3360
      TabIndex        =   2
      Top             =   840
      Width           =   735
   End
   Begin VB.ComboBox cmbBrand 
      Height          =   315
      Left            =   1200
      TabIndex        =   1
      Text            =   "cmbBrand"
      Top             =   840
      Width           =   2055
   End
   Begin VB.ComboBox cmbURL 
      Height          =   315
      Left            =   1200
      TabIndex        =   0
      Text            =   "cmbURL"
      Top             =   360
      Width           =   2895
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      Caption         =   "Brand:"
      Height          =   255
      Left            =   120
      TabIndex        =   4
      Top             =   840
      Width           =   855
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "URL:"
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   360
      Width           =   855
   End
End
Attribute VB_Name = "frmURLBrand"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Dim loading As Boolean


Private Sub btnSel_Click(Index As Integer)
Dim txtSQL$
Dim reply&

    Select Case Index
    Case 0: 'Add
        If cmbURL.ListIndex < 0 Then
            Call MsgBox("You must select a valid URL.", vbOKOnly, "Warning ")
            Exit Sub
        End If
        
        If cmbBrand.ListIndex < 0 Then
            Call MsgBox("You must select a valid Brand.", vbOKOnly, "Warning ")
            Exit Sub
        End If
        
        txtSQL$ = "INSERT INTO trade_extranet VALUES(" & cmbURL.ItemData(cmbURL.ListIndex) & ", " & cmbBrand.ItemData(cmbBrand.ListIndex) & ")"
        If ATTEMPT(0, TRANSACTION, txtSQL$, True) > 0 Then
            Call MsgBox("The Data was successfully saved.", vbOKOnly, "Notice.")
        Else
            Call MsgBox("The Data could not be saved.", vbOKOnly, "Notice.")
        End If
        
        txtSQL$ = "SELECT brand_id, description FROM trade_extranet LEFT JOIN lookup ON brand_id = id AND type = 'BRAND TYPE'"
        txtSQL$ = txtSQL$ & " WHERE url_id = " & cmbURL.ItemData(cmbURL.ListIndex) & "  ORDER BY description"
        Call CLEARHGrid(grdURL, "Brand Code" & vbTab & "Brand")
        Call LoadHGrid(grdURL, txtSQL, "Brand Code" & vbTab & "Brand")
        
    Case 1: 'Remove
        If grdURL.rowsel > 0 Then
            reply& = MsgBox("Are you sure you wish to delete the brand " & grdURL.TextMatrix(grdURL.rowsel, 1) & " from " & cmbURL.List(cmbURL.ListIndex), vbYesNo, "Warning!")
            If reply& = vbNo Then Exit Sub
            txtSQL$ = "DELETE trade_extranet WHERE url_id = " & cmbURL.ItemData(cmbURL.ListIndex) & " AND brand_id = " & grdURL.RowData(grdURL.rowsel)
            If ATTEMPT(0, TRANSACTION, txtSQL$, True) > 0 Then
                txtSQL$ = "SELECT brand_id, description FROM trade_extranet LEFT JOIN lookup ON brand_id = id AND type = 'BRAND TYPE'"
                txtSQL$ = txtSQL$ & " WHERE url_id = " & cmbURL.ItemData(cmbURL.ListIndex) & "  ORDER BY description"
                Call CLEARHGrid(grdURL, "Brand Code" & vbTab & "Brand")
                Call LoadHGrid(grdURL, txtSQL, "Brand Code" & vbTab & "Brand")
            End If
        Else
            Call MsgBox("Please select a row to Remove.", vbOKOnly, "Notice")
        End If

        
    End Select
End Sub

Private Sub cmbURL_Click()
Dim txtSQL$

    txtSQL$ = "SELECT brand_id, description FROM trade_extranet LEFT JOIN lookup ON brand_id = id AND type = 'BRAND TYPE'"
    txtSQL$ = txtSQL$ & " WHERE url_id = " & cmbURL.ItemData(cmbURL.ListIndex) & "  ORDER BY description"
    Call CLEARHGrid(grdURL, "Brand Code" & vbTab & "Brand")
    Call LoadHGrid(grdURL, txtSQL, "Brand Code" & vbTab & "Brand")

End Sub

Private Sub cmdMain_Click()

    Unload Me
    
End Sub

Private Sub Form_Load()
Dim txtSQL$

    grdURL.Cols = 2
    
    grdURL.ColWidth(0) = 0
    grdURL.ColWidth(1) = 3000

    loading = True
    txtSQL$ = "SELECT id,description FROM lookup WHERE type = 'URL' AND id > 0 ORDER BY description"
    Call LoadBox(cmbURL, txtSQL$, 1)
    
    txtSQL$ = "SELECT id,description  FROM lookup WHERE type = 'BRAND TYPE' AND id > 0 ORDER BY description"
    Call LoadBox(cmbBrand, txtSQL$, 1)

End Sub
