VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmDPAddPackagePriceConfiguration 
   Caption         =   "Add Package Price Configuration"
   ClientHeight    =   5610
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   13275
   LinkTopic       =   "Form1"
   ScaleHeight     =   5610
   ScaleWidth      =   13275
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox Text2 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1440
      TabIndex        =   1
      Text            =   "AUTO"
      Top             =   960
      Width           =   1695
   End
   Begin VB.TextBox Text1 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1440
      TabIndex        =   0
      Text            =   "LOAD"
      Top             =   360
      Width           =   1695
   End
   Begin VB.ComboBox cboCurrency 
      Height          =   315
      Left            =   1440
      TabIndex        =   6
      Top             =   3255
      Width           =   1455
   End
   Begin VB.ComboBox cboPackageID 
      Height          =   315
      Left            =   1440
      TabIndex        =   5
      Top             =   2700
      Width           =   6255
   End
   Begin VB.ComboBox cboConfigType 
      Height          =   315
      ItemData        =   "frmDPAddPackagePriceConfiguration.frx":0000
      Left            =   1440
      List            =   "frmDPAddPackagePriceConfiguration.frx":0002
      TabIndex        =   4
      Top             =   2160
      Width           =   2175
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   11640
      TabIndex        =   19
      Top             =   4920
      Width           =   1215
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "Save"
      Height          =   375
      Left            =   10200
      TabIndex        =   18
      Top             =   4920
      Width           =   1215
   End
   Begin VB.Frame fraPrice 
      Caption         =   "Price Config"
      Height          =   1800
      Left            =   7920
      TabIndex        =   29
      Top             =   2760
      Width           =   5055
      Begin VB.TextBox txtPensionerShare 
         Height          =   285
         Left            =   1200
         TabIndex        =   17
         Text            =   "0"
         Top             =   1320
         Width           =   700
      End
      Begin VB.TextBox txtTwinShare 
         Height          =   285
         Left            =   240
         TabIndex        =   16
         Text            =   "0"
         Top             =   1320
         Width           =   700
      End
      Begin VB.TextBox txtPensioner 
         Height          =   285
         Left            =   4080
         TabIndex        =   15
         Text            =   "0"
         Top             =   600
         Width           =   700
      End
      Begin VB.TextBox txtChild 
         Height          =   285
         Left            =   3120
         TabIndex        =   14
         Text            =   "0"
         Top             =   600
         Width           =   700
      End
      Begin VB.TextBox txtTriple 
         Height          =   285
         Left            =   2160
         TabIndex        =   13
         Text            =   "0"
         Top             =   600
         Width           =   700
      End
      Begin VB.TextBox txtSingle 
         Height          =   285
         Left            =   1200
         TabIndex        =   12
         Text            =   "0"
         Top             =   600
         Width           =   700
      End
      Begin VB.TextBox txtTwin 
         Height          =   285
         Left            =   240
         TabIndex        =   11
         Text            =   "0"
         Top             =   600
         Width           =   700
      End
      Begin VB.Label Label16 
         Caption         =   "Share Twin Pens"
         Height          =   255
         Left            =   1200
         TabIndex        =   38
         Top             =   1080
         Width           =   1425
      End
      Begin VB.Label Label3 
         Caption         =   "Share Twin"
         Height          =   255
         Left            =   240
         TabIndex        =   35
         Top             =   1080
         Width           =   825
      End
      Begin VB.Label Label14 
         Caption         =   "Pensioner"
         Height          =   255
         Left            =   4080
         TabIndex        =   34
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label13 
         Caption         =   "Child"
         Height          =   255
         Left            =   3120
         TabIndex        =   33
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label12 
         Caption         =   "Triple"
         Height          =   255
         Left            =   2160
         TabIndex        =   32
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label11 
         Caption         =   "Single"
         Height          =   255
         Left            =   1200
         TabIndex        =   31
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label10 
         Caption         =   "Twin"
         Height          =   255
         Left            =   240
         TabIndex        =   30
         Top             =   360
         Width           =   735
      End
   End
   Begin VB.Frame fraDateRange 
      Caption         =   "Date Range"
      Height          =   975
      Left            =   7920
      TabIndex        =   26
      Top             =   1560
      Width           =   5055
      Begin MSComCtl2.DTPicker dtpStartDate 
         Height          =   285
         Left            =   720
         TabIndex        =   9
         Top             =   420
         Width           =   1605
         _ExtentX        =   2831
         _ExtentY        =   503
         _Version        =   393216
         Format          =   79888385
         CurrentDate     =   43167
      End
      Begin MSComCtl2.DTPicker dtpEndDate 
         Height          =   285
         Left            =   3240
         TabIndex        =   10
         Top             =   420
         Width           =   1600
         _ExtentX        =   2831
         _ExtentY        =   503
         _Version        =   393216
         Format          =   79888385
         CurrentDate     =   43167
      End
      Begin VB.Label Label9 
         Caption         =   "Start:"
         Height          =   255
         Left            =   240
         TabIndex        =   28
         Top             =   480
         Width           =   375
      End
      Begin VB.Label Label8 
         Caption         =   "End:"
         Height          =   255
         Left            =   2760
         TabIndex        =   27
         Top             =   480
         Width           =   495
      End
   End
   Begin VB.Frame fraEffectiveDate 
      Caption         =   "Effective Date and Time"
      Height          =   975
      Left            =   7920
      TabIndex        =   23
      Top             =   360
      Width           =   5055
      Begin VB.TextBox txtEDTime 
         Height          =   285
         Left            =   3240
         MaxLength       =   5
         TabIndex        =   8
         Text            =   "12:00"
         Top             =   420
         Width           =   1605
      End
      Begin MSComCtl2.DTPicker dtpEffectiveDate 
         Height          =   285
         Left            =   720
         TabIndex        =   7
         Top             =   420
         Width           =   1605
         _ExtentX        =   2831
         _ExtentY        =   503
         _Version        =   393216
         Format          =   79888385
         CurrentDate     =   43167
      End
      Begin VB.Label Label7 
         Caption         =   "Time:"
         Height          =   255
         Left            =   2760
         TabIndex        =   25
         Top             =   480
         Width           =   495
      End
      Begin VB.Label Label6 
         Caption         =   "Date:"
         Height          =   255
         Left            =   240
         TabIndex        =   24
         Top             =   480
         Width           =   615
      End
   End
   Begin VB.TextBox txtconfigID 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1440
      TabIndex        =   3
      Text            =   "AUTO"
      Top             =   1560
      Width           =   1695
   End
   Begin VB.Label Label15 
      Alignment       =   1  'Right Justify
      Caption         =   "Batch ID:"
      Height          =   255
      Left            =   120
      TabIndex        =   37
      Top             =   1005
      Width           =   1095
   End
   Begin VB.Label Label4 
      Alignment       =   1  'Right Justify
      Caption         =   "Load Type:"
      Height          =   255
      Left            =   120
      TabIndex        =   36
      Top             =   405
      Width           =   1095
   End
   Begin VB.Label Label5 
      Alignment       =   1  'Right Justify
      Caption         =   "Currency:"
      Height          =   255
      Left            =   120
      TabIndex        =   22
      Top             =   3300
      Width           =   1095
   End
   Begin VB.Label lblPackageID 
      Alignment       =   1  'Right Justify
      Caption         =   "Package:"
      Height          =   255
      Left            =   120
      TabIndex        =   21
      Top             =   2745
      Width           =   1095
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      Caption         =   "Config Type:"
      Height          =   255
      Left            =   120
      TabIndex        =   20
      Top             =   2205
      Width           =   1095
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Config ID:"
      Height          =   255
      Left            =   120
      TabIndex        =   2
      Top             =   1605
      Width           =   1095
   End
End
Attribute VB_Name = "frmDPAddPackagePriceConfiguration"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public lFormHeight             As Long
Public lFormWidth              As Long
Dim CMD1                       As ADODB.Command
        

Private Sub cboPackageID_Click()
Dim txtSQL$

    If cboPackageID.ItemData(cboPackageID.ListIndex) <= 0 Then Exit Sub
    txtSQL$ = "usp_dp_get_dropdownlist 'P', 'sale_curr', " & cboPackageID.ItemData(cboPackageID.ListIndex)
    Call LoadBox_wText(cboCurrency, txtSQL$, 0, "")
    
End Sub

Private Sub cboPackageID_KeyPress(KeyAscii As Integer)
Dim txtSQL$

    If KeyAscii = 13 Then
        If cboPackageID.ListIndex >= 0 Then Exit Sub
        If Len(Trim$(cboPackageID.Text)) <= 0 Then Exit Sub
        txtSQL$ = "SELECT package_id, '(' + convert(varchar(6), package_id) + ') ' + pckg_description FROM dbo.package_header (nolock) WHERE pckg_description LIKE '" & Trim$(FixQuote(cboPackageID.Text)) & "%' AND status1 <> 'C' AND pckg_type <> 1 ORDER BY pckg_description"
        Call LoadBox(cboPackageID, txtSQL$, 0)
    End If

End Sub

Private Sub cboPackageID_LostFocus()
Dim txtSQL$

    If cboPackageID.ListIndex >= 0 Then Exit Sub
    If Len(Trim$(cboPackageID.Text)) <= 0 Then Exit Sub
    txtSQL$ = "SELECT package_id, '(' + convert(varchar(6), package_id) + ') ' + pckg_description FROM dbo.package_header (nolock) WHERE pckg_description LIKE '" & Trim$(FixQuote(cboPackageID.Text)) & "%' AND status1 <> 'C' AND pckg_type <> 1 ORDER BY pckg_description"
    Call LoadBox(cboPackageID, txtSQL$, 0)
    
End Sub

Private Sub cmdCancel_Click()

    Unload Me
    
End Sub

Private Sub cmdSave_Click()
Dim txtSQL As String

    dtpEffectiveDate.Value = Format(dtpEffectiveDate, "DD/MM/YY")
    
    If cboConfigType.ListIndex < 1 Then
        MsgBox "Invalid Config Type", vbOKOnly, GetAppTitle
        cboConfigType.SetFocus
        Exit Sub
    End If
    
    If cboPackageID.ListIndex < 0 Then
        MsgBox "Invalid Package ID", vbOKOnly, GetAppTitle
        cboPackageID.SetFocus
        Exit Sub
    End If

    If cboCurrency.ListIndex < 1 Then
        MsgBox "Invalid Currency", vbOKOnly, GetAppTitle
        cboCurrency.SetFocus
        Exit Sub
    End If
    
    If dtpEffectiveDate < dateTime.Date Then
        MsgBox "Effective date must be greater than or equal to today's date", vbOKOnly, GetAppTitle
        dtpEffectiveDate.SetFocus
        Exit Sub
    End If
    
    If dtpEffectiveDate > dtpEndDate Then
        MsgBox "Effective date must be less than or equal to end date", vbOKOnly, GetAppTitle
        dtpEffectiveDate.SetFocus
        Exit Sub
    End If
    
    If dtpStartDate > dtpEndDate Then
        MsgBox "Start date must be less than or equal to end date", vbOKOnly, GetAppTitle
        dtpEndDate.SetFocus
        Exit Sub
    End If
    
    If Val(txtTwin.Text) + Val(txtSingle.Text) + Val(txtTriple.Text) + Val(txtChild.Text) + Val(txtPensioner.Text) + Val(txtTwinShare.Text) = 0 Then
        MsgBox "At least one Price Config must be entered", vbOKOnly, GetAppTitle
        txtSingle.SetFocus
        Exit Sub
    End If
    
    txtSQL = "exec dbo.usp_dp_package_insertConfig "
    txtSQL = txtSQL & "'" & FixQuote(Trim(cboConfigType.Text)) & "', "
    txtSQL = txtSQL & Trim(cboPackageID.ItemData(cboPackageID.ListIndex)) & ", "
    txtSQL = txtSQL & "'" & FixQuote(mId(Trim(cboPackageID.Text), InStr(1, Trim(cboPackageID.Text), " - ") + 3)) & "', "
    txtSQL = txtSQL & "'" & FixQuote(Trim(dtpEffectiveDate & " " & Trim(txtEDTime.Text))) & "', "
    txtSQL = txtSQL & "'" & FixQuote(Trim(dtpStartDate.Value)) & "', "
    txtSQL = txtSQL & "'" & FixQuote(Trim(dtpEndDate.Value)) & "', "
    txtSQL = txtSQL & "'" & FixQuote(Trim(cboCurrency.Text)) & "', "
    txtSQL = txtSQL & "''," ' Sale_Code
    txtSQL = txtSQL & Val(Trim(txtTwin.Text)) & ", "
    txtSQL = txtSQL & Val(Trim(txtSingle.Text)) & ", "
    txtSQL = txtSQL & Val(Trim(txtTriple.Text)) & ", "
    txtSQL = txtSQL & Val(Trim(txtChild.Text)) & ", "
    txtSQL = txtSQL & Val(Trim(txtPensioner.Text)) & ", "
    txtSQL = txtSQL & Val(Trim(txtTwinShare.Text)) & ", "
    txtSQL = txtSQL & Val(Trim(txtPensionerShare.Text))
             
    If ATTEMPT(0, STOREDPROC, txtSQL, False) < 0 Then
        MsgBox "Save config failed!", vbCritical, GetAppTitle
        Exit Sub
    End If
    MsgBox "Save config completed", vbOKOnly, GetAppTitle
            
    frmDPDynamicPricingMaintenance.bDataChanged = True
    
    Call Unload(Me)
    
End Sub



Private Sub Form_Load()
Dim txtSQL$
    
    Call InitForm(Me)
    
    ' Default date's
    dtpEffectiveDate.Value = dateTime.Date
    dtpStartDate.Value = dateTime.Date
    dtpEndDate.Value = dateTime.Date
    
    ' Load the config types
    txtSQL$ = "usp_dp_get_dropdownlist 'P', 'config_type', 0"
    Call LoadBox_wText(cboConfigType, txtSQL$, 0, "")

End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub txtEDTime_KeyPress(KeyAscii As Integer)
Dim i   As Integer
    
    Select Case KeyAscii
        Case 8, 58, 48, 49, 50, 51, 52, 53, 54, 55, 56, 57
        Case Else
            KeyAscii = 0
    End Select
    
    If KeyAscii = 58 And InStr(1, txtEDTime.Text, ":") > 0 Then
        KeyAscii = 0
    End If
        
End Sub

Private Sub txtEDTime_LostFocus()

    Dim iHH As Integer
    Dim iMM As Integer
    
    If Trim$(txtEDTime.Text) <> "" Then
        If Len(Trim$(txtEDTime.Text)) <> 5 Then
            MsgBox "Time must be blank or in the format HH:MM", vbCritical
            txtEDTime.SetFocus
            Exit Sub
        End If
        iHH = Val(mId(txtEDTime.Text, 1, 2))
        iMM = Val(mId(txtEDTime.Text, 4, 2))
        If iHH > 23 Then
            MsgBox "Invalid Hour value", vbCritical
            txtEDTime.SetFocus
            Exit Sub
        End If
        If iMM > 59 Then
            MsgBox "Invalid Minute value", vbCritical
            txtEDTime.SetFocus
            Exit Sub
        End If
    End If
    
End Sub

Private Sub txtTwin_KeyPress(KeyAscii As Integer)

    If Not IsNumeric(txtTwin.Text & Chr(KeyAscii)) And Not KeyAscii = 8 Then KeyAscii = 0
    
End Sub

Private Sub txtSingle_KeyPress(KeyAscii As Integer)

    If Not IsNumeric(txtSingle.Text & Chr(KeyAscii)) And Not KeyAscii = 8 Then KeyAscii = 0
    
End Sub

Private Sub txtTriple_KeyPress(KeyAscii As Integer)

    If Not IsNumeric(txtTriple.Text & Chr(KeyAscii)) And Not KeyAscii = 8 Then KeyAscii = 0
    
End Sub

Private Sub txtChild_KeyPress(KeyAscii As Integer)

    If Not IsNumeric(txtChild.Text & Chr(KeyAscii)) And Not KeyAscii = 8 Then KeyAscii = 0
    
End Sub

Private Sub txtPensioner_KeyPress(KeyAscii As Integer)

    If Not IsNumeric(txtPensioner.Text & Chr(KeyAscii)) And Not KeyAscii = 8 Then KeyAscii = 0
    
End Sub

Private Sub txtTwinShare_KeyPress(KeyAscii As Integer)

    If Not IsNumeric(txtTwin.Text & Chr(KeyAscii)) And Not KeyAscii = 8 Then KeyAscii = 0

End Sub
