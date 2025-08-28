VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmFindRef 
   Caption         =   "Reference"
   ClientHeight    =   8265
   ClientLeft      =   600
   ClientTop       =   675
   ClientWidth     =   13140
   Icon            =   "frmFindRef.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   8265
   ScaleWidth      =   13140
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   4
      Left            =   2160
      MaxLength       =   50
      TabIndex        =   22
      Top             =   7320
      Width           =   7665
   End
   Begin VB.CheckBox chkThird 
      Caption         =   "&Third Party"
      Height          =   255
      Left            =   240
      TabIndex        =   14
      Top             =   6000
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H80000004&
      Caption         =   "Search Criteria"
      Height          =   1095
      Left            =   120
      TabIndex        =   2
      Top             =   360
      Width           =   8415
      Begin VB.TextBox txt 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   120
         TabIndex        =   11
         Top             =   600
         Width           =   5295
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "Find"
         Height          =   375
         Index           =   0
         Left            =   6600
         TabIndex        =   12
         Top             =   600
         Width           =   1575
      End
      Begin VB.OptionButton opt 
         BackColor       =   &H80000004&
         Caption         =   "Name"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   3
         Top             =   240
         Value           =   -1  'True
         Width           =   855
      End
      Begin VB.OptionButton opt 
         BackColor       =   &H80000004&
         Caption         =   "IATA"
         Height          =   255
         Index           =   2
         Left            =   2280
         TabIndex        =   5
         Top             =   240
         Width           =   735
      End
      Begin VB.OptionButton opt 
         BackColor       =   &H80000004&
         Caption         =   "State"
         Height          =   255
         Index           =   3
         Left            =   3360
         TabIndex        =   6
         Top             =   240
         Width           =   735
      End
      Begin VB.OptionButton opt 
         BackColor       =   &H80000004&
         Caption         =   "Zip"
         Height          =   255
         Index           =   5
         Left            =   5400
         TabIndex        =   8
         Top             =   240
         Width           =   615
      End
      Begin VB.OptionButton opt 
         BackColor       =   &H80000004&
         Caption         =   "City"
         Height          =   255
         Index           =   4
         Left            =   4440
         TabIndex        =   7
         Top             =   240
         Width           =   615
      End
      Begin VB.OptionButton opt 
         BackColor       =   &H80000004&
         Caption         =   "Phone"
         Height          =   255
         Index           =   6
         Left            =   6240
         TabIndex        =   9
         Top             =   240
         Width           =   855
      End
      Begin VB.OptionButton opt 
         BackColor       =   &H80000004&
         Caption         =   "E-mail"
         Height          =   255
         Index           =   7
         Left            =   7440
         TabIndex        =   10
         Top             =   240
         Width           =   855
      End
      Begin VB.OptionButton opt 
         BackColor       =   &H80000004&
         Caption         =   "ID #"
         Height          =   255
         Index           =   1
         Left            =   1200
         TabIndex        =   4
         Top             =   240
         Width           =   855
      End
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   0
      ScaleHeight     =   615
      ScaleWidth      =   13140
      TabIndex        =   25
      Top             =   7650
      Width           =   13140
      Begin VB.CommandButton btnsel 
         Caption         =   "&OK"
         Height          =   375
         Index           =   1
         Left            =   9120
         TabIndex        =   23
         Top             =   120
         Width           =   1215
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "&Cancel"
         Height          =   375
         Index           =   2
         Left            =   11760
         TabIndex        =   24
         Top             =   120
         Width           =   1215
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00808080&
         Index           =   3
         X1              =   0
         X2              =   13080
         Y1              =   0
         Y2              =   0
      End
      Begin VB.Line Line1 
         BorderColor     =   &H80000009&
         Index           =   2
         X1              =   0
         X2              =   13080
         Y1              =   15
         Y2              =   0
      End
   End
   Begin MSFlexGridLib.MSFlexGrid grdList 
      Height          =   4335
      Left            =   120
      TabIndex        =   13
      Top             =   1560
      Width           =   12855
      _ExtentX        =   22675
      _ExtentY        =   7646
      _Version        =   393216
      Cols            =   5
      SelectionMode   =   1
      AllowUserResizing=   1
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   3
      Left            =   2160
      MaxLength       =   50
      TabIndex        =   21
      Top             =   7080
      Width           =   7665
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   2
      Left            =   2160
      MaxLength       =   50
      TabIndex        =   20
      Top             =   6840
      Width           =   7665
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   1
      Left            =   2160
      MaxLength       =   50
      TabIndex        =   19
      Top             =   6600
      Width           =   7665
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   0
      Left            =   2160
      MaxLength       =   50
      TabIndex        =   17
      Top             =   6360
      Width           =   7665
   End
   Begin VB.OptionButton optRef 
      Caption         =   "Search for Supplier"
      Height          =   255
      Index           =   1
      Left            =   2400
      TabIndex        =   1
      Top             =   120
      Width           =   1815
   End
   Begin VB.OptionButton optRef 
      Caption         =   "Search for Customer"
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Value           =   -1  'True
      Width           =   1815
   End
   Begin VB.Label lblThird 
      BackColor       =   &H80000004&
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   2160
      TabIndex        =   15
      Top             =   6000
      Width           =   8895
      WordWrap        =   -1  'True
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Address:"
      Height          =   255
      Index           =   2
      Left            =   1095
      TabIndex        =   18
      Top             =   6600
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Nam&e:"
      Height          =   255
      Index           =   1
      Left            =   1080
      TabIndex        =   16
      Top             =   6360
      Width           =   975
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   13200
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000009&
      Index           =   1
      X1              =   0
      X2              =   13080
      Y1              =   15
      Y2              =   0
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "F&ind"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Apply"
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
Attribute VB_Name = "frmFindRef"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Boolean
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub btnsel_Click(Index As Integer)
    flemnu_Click (Index)
End Sub
Private Sub chkThird_Click()
Dim txtSQL$
Dim i As Integer
   
    'Screen option to "search for customer" is selected
    lblThird.Caption = ""
    If optRef(0).Value = True Then
        If chkThird.Value = vbChecked Then
            'Display Third Party Address of customer
            txtSQL$ = "SELECT name, post_address_1, post_address_2, post_address_3, post_city + ', ' + post_state + ' ' + post_zip + ' '+ post_country as address_4 "
            txtSQL$ = txtSQL & " FROM customer_view WHERE customer_id = " & Val(lblThird.Tag)
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                Me.Tag = Val(lblThird.Tag)
                For i = 0 To 4
                    If Not vb6IsNull(RECSET(0).fields(i).Value) Then
                        txtItem(i).Text = Trim$(RECSET(0).fields(i).Value)
                    Else
                        txtItem(i).Text = ""
                    End If
                Next i
                lblThird.Caption = Format(RECSET(0)("name"))
            Else
                Me.Tag = 0
                txtItem(0).Text = ""
                txtItem(1).Text = ""
                txtItem(2).Text = ""
                txtItem(3).Text = ""
                txtItem(4).Text = ""
                lblThird.Caption = ""
            End If
        Else    'Display customers postal address
            txtSQL$ = "SELECT name, post_address_1, post_address_2, post_address_3, post_city + ', ' + post_state + ' ' + post_zip + ' '+ post_country as address_4 "
            txtSQL$ = txtSQL & " FROM customer_view WHERE customer_id = " & grdList.RowData(grdList.row)
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                Me.Tag = grdList.RowData(grdList.row)
                For i = 0 To 4
                    If Not vb6IsNull(RECSET(0).fields(i).Value) Then
                        txtItem(i).Text = Trim$(RECSET(0).fields(i).Value)
                    Else
                        txtItem(i).Text = ""
                    End If
                Next i
            Else
                Me.Tag = 0
                txtItem(0).Text = ""
                txtItem(1).Text = ""
                txtItem(2).Text = ""
                txtItem(3).Text = ""
                txtItem(4).Text = ""
                lblThird.Caption = ""
            End If
        End If
    Else    'Screen option to "search for supplier" is selected
        If chkThird.Value = vbChecked Then
            'Display Third Party Address of supplier
            txtSQL$ = "SELECT name, bil_address_1, bil_address_2, bil_address_3,  bil_city + ', ' + state + ' ' + bil_zip + ' '+ country as bil_address_4, name FROM supplier_billing_view WHERE supplier_id = " & Val(lblThird.Tag)
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                Me.Tag = Val(lblThird.Tag)
                For i = 0 To 4
                    If Not vb6IsNull(RECSET(0).fields(i).Value) Then
                        txtItem(i).Text = Trim$(RECSET(0).fields(i).Value)
                    Else
                        txtItem(i).Text = ""
                    End If
                Next i
                lblThird.Caption = Format(RECSET(0)("name"))
            Else
                Me.Tag = 0
                txtItem(0).Text = ""
                txtItem(1).Text = ""
                txtItem(2).Text = ""
                txtItem(3).Text = ""
                txtItem(4).Text = ""
                lblThird.Caption = ""
            End If
        Else
            'Display suppliers location address
            txtSQL$ = "SELECT name, bil_address_1, bil_address_2, bil_address_3,  bil_city + ', ' + state + ' ' + bil_zip + ' '+ country as bil_address_4, name FROM supplier_billing_view WHERE supplier_id = " & grdList.RowData(grdList.row)
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                Me.Tag = grdList.RowData(grdList.row)
                For i = 0 To 4
                    If Not vb6IsNull(RECSET(0).fields(i).Value) Then
                        txtItem(i).Text = Trim$(RECSET(0).fields(i).Value)
                    Else
                        txtItem(i).Text = ""
                    End If
                Next i
            Else
                Me.Tag = 0
                txtItem(0).Text = ""
                txtItem(1).Text = ""
                txtItem(2).Text = ""
                txtItem(3).Text = ""
                txtItem(4).Text = ""
                lblThird.Caption = ""
            End If
        End If
    End If

End Sub
Private Sub flemnu_Click(Index As Integer)
Dim Ref As String
Dim txtSQL$

    Select Case Index
    Case 0:     'Find transaction
        If Len(txt.Text) <= 2 And Not (opt(1).Value = True Or opt(3).Value = True) Then
            MsgBox ("You must enter at least three characters.")
            txt.SetFocus
            Exit Sub
        End If
        txtItem(0).Text = ""
        txtItem(1).Text = ""
        txtItem(2).Text = ""
        txtItem(3).Text = ""
        txtItem(4).Text = ""
        Call LoadTransactions

    Case 1:     'Apply
        gCHANGE = True
        Me.Hide
    Case 2:     'Cancel
        Unload Me
    End Select
End Sub
Private Sub Form_Activate()

    If optRef(0).Value = True Then
        optRef_Click (0)
    Else
        optRef_Click (1)
    End If
    txt.SetFocus
    Loading = False
    txtItem(0).Text = ""
    txtItem(1).Text = ""
    txtItem(2).Text = ""
    txtItem(3).Text = ""
    txtItem(4).Text = ""
End Sub
Private Sub Form_Load()

    Call InitForm(Me)
    Call PlaceForm(Me)
    Loading = True
    gCHANGE = False
    lblThird.Caption = ""
    Me.Tag = 0
    
End Sub
Private Sub LoadTransactions()
Dim txtSQL$, clp$

    'build sql and sort string
    txt.Text = Trim$(txt.Text)
    If optRef(0).Value = True Then
        grdList.Cols = 8
        grdList.ColWidth(0) = 0
        grdList.ColWidth(1) = 750
        grdList.ColWidth(2) = 4000
        grdList.ColWidth(3) = 1500
        grdList.ColWidth(4) = 1000
        grdList.ColWidth(5) = 1200
        grdList.ColWidth(6) = 1700
        grdList.ColWidth(7) = 2800
        
        txtSQL$ = "SELECT customer_id, customer_id as customer_idx, name, IATA_number, post_state, post_zip, phone_1, e_mail FROM customer_view WHERE "
        If opt(0).Value = True Then
            txtSQL$ = txtSQL & "agency_chain_code_desc LIKE '%" & FixQuote(txt.Text) & "%' OR name LIKE '%" & FixQuote(txt.Text) & "%' ORDER BY name"
        ElseIf opt(1).Value = True Then
            txtSQL$ = txtSQL & "customer_id = " & Val(txt.Text) & " ORDER BY customer_id"
        ElseIf opt(2).Value = True Then
            txtSQL$ = txtSQL & "IATA_number LIKE '%" & FixQuote(txt.Text) & "%' ORDER BY IATA_number"
        ElseIf opt(3).Value = True Then
            txtSQL$ = txtSQL & "state LIKE '%" & FixQuote(txt.Text) & "%' ORDER BY state"
        ElseIf opt(4).Value = True Then
            txtSQL$ = txtSQL & "city LIKE '%" & FixQuote(txt.Text) & "%' ORDER BY city"
        ElseIf opt(5).Value = True Then
            txtSQL$ = txtSQL & "zip LIKE '%" & FixQuote(txt.Text) & "%' ORDER BY zip"
        ElseIf opt(6).Value = True Then
            txtSQL$ = txtSQL & "phone_1 LIKE '%" & FixQuote(txt.Text) & "%' ORDER BY phone_1"
        ElseIf opt(7).Value = True Then
            txtSQL$ = txtSQL & "e_mail LIKE '%" & FixQuote(txt.Text) & "%' ORDER BY e_mail"
        End If
        Call LoadGrid(grdList, txtSQL$, "ID #" & vbTab & "Customer" & vbTab & "IATA" & vbTab & "Postal State" & vbTab & "Postal Zip" & vbTab & "Phone" & vbTab & "E-mail")
    Else
        grdList.Cols = 7
        grdList.ColWidth(0) = 0
        grdList.ColWidth(1) = 750
        grdList.ColWidth(2) = 3500
        grdList.ColWidth(3) = 2800
        grdList.ColWidth(4) = 2500
        grdList.ColWidth(5) = 1500
        grdList.ColWidth(6) = 1500
        
        txtSQL$ = "SELECT supplier_id, supplier_id as supplier_idx, name, rtrim(bil_city) + ', ' + rtrim(country), e_mail, fax, phone FROM dbo.supplier_billing_view WHERE "
        If opt(0).Value = True Then
            txtSQL$ = txtSQL & " name LIKE '%" & FixQuote(txt.Text) & "%'"
        ElseIf opt(1).Value = True Then
            txtSQL$ = txtSQL & " supplier_id = " & Val(txt.Text)
        ElseIf opt(4).Value = True Then
            txtSQL$ = txtSQL & " bil_city LIKE '%" & FixQuote(txt.Text) & "%'"
        End If
        txtSQL$ = txtSQL & " ORDER BY name"
        Call LoadGrid(grdList, txtSQL$, "ID #" & vbTab & "Supplier" & vbTab & "City/Country" & vbTab & "Email" & vbTab & "Fax" & vbTab & "Phone")
    End If
    grdList.row = 1
    Call grdList_Click
    
End Sub

Private Sub Form_Resize()

   Call ResizeMe(Me)
   
End Sub

Private Sub grdList_Click()
Dim txtSQL$
Dim i As Integer

    Me.Tag = 0
    If grdList.RowData(grdList.row) > 0 Then
        ' Screen option to "search for customer" is selected
        If optRef(0).Value = True Then
            txtSQL$ = "SELECT third_party_id FROM customer WHERE customer_id = " & grdList.RowData(grdList.row)
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                If RECSET(0)("third_party_id") > 0 Then
                    lblThird.Tag = RECSET(0)("third_party_id")
                    lblThird.Caption = ""
                    chkThird.enabled = True
                    chkThird.Value = vbChecked
                    Call chkThird_Click
                Else
                    lblThird.Tag = 0
                    lblThird.Caption = ""
                    chkThird.enabled = False
                    chkThird.Value = vbUnchecked
                    Call chkThird_Click
                End If
            Else
                txtItem(0).Text = ""
                txtItem(1).Text = ""
                txtItem(2).Text = ""
                txtItem(3).Text = ""
                txtItem(4).Text = ""
            End If
        Else
            'Screen option to "search for supplier" is selected
            txtSQL$ = "SELECT third_party_id FROM supplier WHERE supplier_id = " & grdList.RowData(grdList.row)
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                If RECSET(0)("third_party_id") > 0 Then
                    lblThird.Tag = RECSET(0)("third_party_id")
                    lblThird.Caption = ""
                    chkThird.enabled = True
                    chkThird.Value = vbChecked
                    Call chkThird_Click
                Else
                    lblThird.Tag = 0
                    lblThird.Caption = ""
                    chkThird.enabled = False
                    chkThird.Value = vbUnchecked
                    Call chkThird_Click
                End If
            End If
        End If
    End If
    
End Sub
Private Sub grdList_DblClick()
    flemnu_Click (1)
End Sub
Private Sub grdList_RowColChange()
    Call grdList_Click
End Sub
Private Sub opt_Click(Index As Integer)
    If Not Loading Then txt.SetFocus
End Sub
Private Sub optRef_Click(Index As Integer)

    opt(0).Value = True
    If Index = 0 Then
        opt(2).enabled = True
        opt(3).enabled = True
        opt(5).enabled = True
        opt(6).enabled = True
        opt(7).enabled = True
        chkThird.enabled = True
        lblThird.enabled = True
    Else
        opt(2).enabled = False
        opt(3).enabled = False
        opt(5).enabled = False
        opt(6).enabled = False
        opt(7).enabled = False
        chkThird.enabled = True
        lblThird.enabled = True
    End If
    Call opt_Click(0)
    
End Sub
Private Sub txt_GotFocus()
    txt.SelStart = 0
    txt.SelLength = Len(txt)
End Sub
Private Sub txt_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Len(txt.Text) < 3 Then
            MsgBox ("You must enter at least three characters.")
            txt.SetFocus
        Else
            txtItem(0).Text = ""
            txtItem(1).Text = ""
            txtItem(2).Text = ""
            Call LoadTransactions
        End If
    End If
End Sub
Private Sub txtItem_GotFocus(Index As Integer)
    txtItem(Index).SelStart = 0
    txtItem(Index).SelLength = Len(txtItem(Index))
End Sub
