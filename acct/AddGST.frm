VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAddGST 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "GST/VAT"
   ClientHeight    =   5250
   ClientLeft      =   2460
   ClientTop       =   3015
   ClientWidth     =   7605
   ForeColor       =   &H80000008&
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   5250
   ScaleWidth      =   7605
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox cmbState 
      Height          =   315
      Left            =   240
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   1200
      Width           =   4335
   End
   Begin MSComCtl2.DTPicker dteBegin 
      Height          =   315
      Left            =   240
      TabIndex        =   4
      Top             =   1920
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   556
      _Version        =   393216
      Format          =   79757313
      CurrentDate     =   37222
   End
   Begin VB.ComboBox cmbCnty 
      Height          =   315
      Left            =   240
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   360
      Width           =   4335
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "Save"
      Height          =   375
      Left            =   6240
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   240
      Width           =   1095
   End
   Begin VB.CommandButton btnCan 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   6240
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   720
      Width           =   1095
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   1545
      Index           =   1
      Left            =   240
      MaxLength       =   255
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   8
      Top             =   3360
      Width           =   7065
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   0
      Left            =   240
      MaxLength       =   5
      TabIndex        =   6
      Top             =   2520
      Width           =   828
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&State:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   4
      Left            =   240
      TabIndex        =   11
      Top             =   840
      Width           =   1695
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&GST/VAT %:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   3
      Left            =   240
      TabIndex        =   5
      Top             =   2280
      Width           =   1695
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "Begin &Date:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   3
      Top             =   1680
      Width           =   1695
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "Co&mments:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   7
      Top             =   3000
      Width           =   1695
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&Country:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   1695
   End
End
Attribute VB_Name = "frmAddGST"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.

Private Sub btnCan_Click()

    Unload Me

End Sub

Private Sub btnOK_Click()
Dim i As Integer
Dim txtSQL$
Dim state As Integer

    If IsNumeric(txtItem(0).Text) Then
        If Val(txtItem(0).Text) <= 0 Then
            Call MsgBox("Enter a Valid Percentage before Saving.", vbExclamation, GetAppTitle)
            txtItem(0).SetFocus
            Exit Sub
        End If
    Else
        Call MsgBox("Enter a Valid Percentage before Saving.", vbExclamation, GetAppTitle)
        txtItem(0).SetFocus
        Exit Sub
    End If
    
    txtItem(1).Text = FixQuote(txtItem(1).Text)
        
    If cmbState.ListIndex > -1 Then
        state = cmbState.ItemData(cmbState.ListIndex)
    Else
        state = 0
    End If
    If gMODIFY Then
        txtSQL$ = "UPDATE gst_vat SET country_id = " & cmbCnty.ItemData(cmbCnty.ListIndex) & ", state_id = " & state & ", begin_date = '" & dteBegin.Value & "', gst_vat = " & Val(txtItem(0).Text) / 100 & ", comments = '" & txtItem(1).Text & "' WHERE country_id = " & cmbCnty.Tag & " AND state_id = " & cmbState.Tag & " AND begin_date = '" & dteBegin.Tag & "'"
    Else
        txtSQL$ = "INSERT INTO gst_vat (country_id, state_id, begin_date, gst_vat, comments) values (" & cmbCnty.ItemData(cmbCnty.ListIndex) & ", " & state & ", '" & dteBegin.Value & "', " & Val(txtItem(0).Text) / 100 & ", '" & txtItem(1).Text & "')"
    End If
    If ATTEMPT(0, TRANSACTION, txtSQL$, False) >= 0 Then
        gCHANGE = True
        Me.Hide
    End If

End Sub
Private Sub cmbCnty_Click()
Dim txtSQL$
    If cmbCnty.ListIndex > -1 Then
        txtSQL$ = "SELECT state_id, state_name FROM state WHERE country_id = " & cmbCnty.ItemData(cmbCnty.ListIndex) & " ORDER BY state_name"
        Call LoadBox_wText(cmbState, txtSQL, 0, "ALL")
    End If
End Sub

Private Sub Form_Load()
Dim txtSQL$

    gCHANGE = False
    btnOK.enabled = False
    dteBegin.Format = dtpCustom
    dteBegin.CustomFormat = gDateFmt
    dteBegin.Value = Format(Now, gDateFmt)
    
    txtSQL$ = "SELECT country_id, rtrim(country_name) FROM country ORDER BY country_name"
    Call LoadBox(cmbCnty, txtSQL$, 0)
    
    txtSQL$ = "SELECT state_id, rtrim(state_name) FROM state WHERE country_id = " & cmbCnty.ItemData(cmbCnty.ListIndex) & " ORDER BY state_name"
    Call LoadBox(cmbState, txtSQL$, 0)
    
End Sub

Private Sub txtitem_Change(Index As Integer)
    
    btnOK.enabled = True

End Sub

Private Sub txtItem_GotFocus(Index As Integer)

    txtItem(Index).SelStart = 0
    txtItem(Index).SelLength = Len(txtItem(Index).Text)
    
End Sub

Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)

    If KeyAscii = 13 Then
        Call btnOK_Click
        Exit Sub
    End If

End Sub

