VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmFindRefSel 
   Caption         =   "Reference"
   ClientHeight    =   9330
   ClientLeft      =   3000
   ClientTop       =   1755
   ClientWidth     =   13245
   Icon            =   "frmFindRefSel.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   9330
   ScaleWidth      =   13245
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   0
      ScaleHeight     =   615
      ScaleWidth      =   13245
      TabIndex        =   16
      Top             =   8715
      Width           =   13245
      Begin VB.CommandButton btnsel 
         Caption         =   "Cancel"
         Height          =   375
         Index           =   4
         Left            =   11400
         TabIndex        =   15
         Top             =   120
         Width           =   1215
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "OK"
         Height          =   375
         Index           =   2
         Left            =   8760
         TabIndex        =   14
         Top             =   120
         Width           =   1215
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00808080&
         Index           =   3
         X1              =   0
         X2              =   13320
         Y1              =   0
         Y2              =   0
      End
      Begin VB.Line Line1 
         BorderColor     =   &H80000009&
         Index           =   2
         X1              =   0
         X2              =   13320
         Y1              =   15
         Y2              =   0
      End
   End
   Begin MSFlexGridLib.MSFlexGrid grdRef 
      Height          =   6015
      Left            =   120
      TabIndex        =   11
      Top             =   2160
      Width           =   12975
      _ExtentX        =   22886
      _ExtentY        =   10610
      _Version        =   393216
      SelectionMode   =   1
      AllowUserResizing=   1
   End
   Begin VB.CheckBox chkThird 
      Caption         =   "Third Party Supplier"
      Height          =   255
      Left            =   120
      TabIndex        =   12
      Top             =   8280
      Width           =   1935
   End
   Begin VB.OptionButton optRef 
      Caption         =   "Search for Supplier"
      Height          =   255
      Index           =   1
      Left            =   2520
      TabIndex        =   1
      Top             =   240
      Width           =   1815
   End
   Begin VB.OptionButton optRef 
      Caption         =   "Search for Customer"
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   0
      Left            =   360
      TabIndex        =   0
      Top             =   240
      Value           =   -1  'True
      Width           =   1815
   End
   Begin VB.Frame Frame1 
      Caption         =   "Search Criteria"
      Height          =   1215
      Left            =   120
      TabIndex        =   2
      Top             =   600
      Width           =   6855
      Begin VB.OptionButton opt 
         Caption         =   "Id"
         Height          =   255
         Index           =   7
         Left            =   1000
         TabIndex        =   19
         Top             =   360
         Width           =   495
      End
      Begin VB.OptionButton opt 
         Caption         =   "E-mail"
         Height          =   255
         Index           =   6
         Left            =   5880
         TabIndex        =   18
         Top             =   360
         Width           =   855
      End
      Begin VB.OptionButton opt 
         Caption         =   "Phone"
         Height          =   255
         Index           =   5
         Left            =   4920
         TabIndex        =   17
         Top             =   360
         Width           =   855
      End
      Begin VB.OptionButton opt 
         Caption         =   "City"
         Height          =   255
         Index           =   3
         Left            =   3360
         TabIndex        =   6
         Top             =   360
         Width           =   615
      End
      Begin VB.OptionButton opt 
         Caption         =   "Zip"
         Height          =   255
         Index           =   4
         Left            =   4200
         TabIndex        =   7
         Top             =   360
         Width           =   615
      End
      Begin VB.OptionButton opt 
         Caption         =   "State"
         Height          =   255
         Index           =   2
         Left            =   2520
         TabIndex        =   5
         Top             =   360
         Width           =   735
      End
      Begin VB.OptionButton opt 
         Caption         =   "IATA"
         Height          =   255
         Index           =   1
         Left            =   1680
         TabIndex        =   4
         Top             =   360
         Width           =   735
      End
      Begin VB.OptionButton opt 
         Caption         =   "Name"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   3
         Top             =   360
         Value           =   -1  'True
         Width           =   855
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "Find"
         Height          =   375
         Index           =   0
         Left            =   5040
         TabIndex        =   9
         Top             =   720
         Width           =   1575
      End
      Begin VB.TextBox txt 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   120
         TabIndex        =   8
         Top             =   720
         Width           =   4695
      End
   End
   Begin VB.Label lblThird 
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   2280
      TabIndex        =   13
      Top             =   4800
      Width           =   3855
      WordWrap        =   -1  'True
   End
   Begin VB.Label lbl 
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "List "
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   10
      Top             =   1920
      Width           =   1815
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000009&
      Index           =   1
      X1              =   0
      X2              =   13200
      Y1              =   15
      Y2              =   15
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   13200
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Find"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   4
      End
   End
End
Attribute VB_Name = "frmFindRefSel"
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
    Call flemnu_Click(Index)
End Sub
Private Sub flemnu_Click(Index As Integer)
Dim Ref As String
Dim txtSQL$

    Select Case Index
    Case 0:     'Find transaction
        If Len(txt.Text) <= 1 Then
            MsgBox "You must enter at least two characters.", vbInformation, GetAppTitle
            txt.SetFocus
            Exit Sub
        ElseIf opt(7).Value = True And Not IsNumeric(txt.Text) Then
            MsgBox "Id must be numeric.", vbInformation, GetAppTitle
            txt.SetFocus
            Exit Sub
        End If
        Call LoadTransactions
    Case 2:     'Apply to
        gCHANGE = True
        Me.Hide
    Case 4:     'Cancel
        Unload Me
    End Select
    
End Sub
Private Sub Form_Activate()
    If optRef(0).Value = True Then
        optRef_Click (0)
    Else
        optRef_Click (1)
    End If
    btnsel(2).enabled = False
    txt.SetFocus
    Loading = False
End Sub
Private Sub Form_Load()
    Loading = True
    gCHANGE = False
    grdRef.Cols = 7
    grdRef.ColWidth(0) = 0
    
    Call InitForm(Me)
    
End Sub
Private Sub LoadTransactions()
Dim txtSQL$, clp$
    
    'build sql and sort string
    txt.Text = Trim$(txt.Text)
    If optRef(0).Value = True Then
        grdRef.Cols = 7
        grdRef.ColWidth(1) = 4000
        grdRef.ColAlignment(1) = flexAlignLeftTop
        grdRef.ColWidth(2) = 1400
        grdRef.ColAlignment(2) = flexAlignLeftTop
        grdRef.ColWidth(3) = 1400
        grdRef.ColAlignment(3) = flexAlignLeftTop
        grdRef.ColWidth(4) = 1400
        grdRef.ColAlignment(4) = flexAlignLeftTop
        grdRef.ColWidth(5) = 1400
        grdRef.ColAlignment(5) = flexAlignLeftTop
        grdRef.ColWidth(6) = 2500
        grdRef.ColAlignment(6) = flexAlignLeftTop
        
        txtSQL$ = "SELECT customer_id, '(' + rtrim(convert(varchar(6), customer_id)) + ') ' + name, IATA_number, state, " & _
            "zip, phone_1, e_mail FROM dbo.customer_view WHERE agency_status_code <> 2 and "
        If opt(0).Value = True Then
            txtSQL$ = txtSQL & "agency_chain_code_desc LIKE '" & _
                FixQuote(txt.Text) & "%' OR name LIKE '" & _
                FixQuote(txt.Text) & "%'"
        ElseIf opt(1).Value = True Then
            txtSQL$ = txtSQL & "IATA_number = '" & FixQuote(txt.Text) & "' "
        ElseIf opt(2).Value = True Then
            txtSQL$ = txtSQL & "state LIKE '" & FixQuote(txt.Text) & "%'"
        ElseIf opt(4).Value = True Then
            txtSQL$ = txtSQL & "zip LIKE '" & FixQuote(txt.Text) & "%'"
        ElseIf opt(5).Value = True Then
            txtSQL$ = txtSQL & "phone_1 LIKE '" & FixQuote(txt.Text) & "%'"
        ElseIf opt(6).Value = True Then
            txtSQL$ = txtSQL & "e_mail LIKE '" & FixQuote(txt.Text) & "%'"
        ElseIf opt(7).Value = True Then
            txtSQL$ = txtSQL & "customer_id = " & Trim$(txt.Text)
        End If
        Call LoadGrid(grdRef, txtSQL$, "Customer" & vbTab & "IATA" & vbTab & "State" & vbTab & "Zip" & vbTab & "Phone" & vbTab & "E-mail")
    Else
        grdRef.Cols = 6
        grdRef.ColWidth(1) = 4500
        grdRef.ColAlignment(1) = flexAlignLeftTop
        grdRef.ColWidth(2) = 2400
        grdRef.ColAlignment(2) = flexAlignLeftTop
        grdRef.ColWidth(3) = 2700
        grdRef.ColAlignment(3) = flexAlignLeftTop
        grdRef.ColWidth(4) = 1800
        grdRef.ColAlignment(4) = flexAlignLeftTop
        grdRef.ColWidth(5) = 1800
        grdRef.ColAlignment(5) = flexAlignLeftTop
        
        txtSQL$ = "SELECT supplier_id, '(' + rtrim(convert(varchar(6), supplier_id)) + ') ' + name, rtrim(city_name) + ', ' + rtrim(country_name), e_mail, fax, phone FROM dbo.supplier_message_view WHERE "
        If opt(0).Value = True Then
            txtSQL$ = txtSQL & "name LIKE '" & FixQuote(txt.Text) & "%'"
        ElseIf opt(3).Value = True Then
            txtSQL$ = txtSQL & "city_name LIKE '" & FixQuote(txt.Text) & "%'"
        ElseIf opt(7).Value = True Then
            txtSQL$ = txtSQL & "supplier_id = " & Trim$(txt.Text)
        End If
        txtSQL$ = txtSQL & " ORDER BY name"
        Call LoadGrid(grdRef, txtSQL$, "Supplier" & vbTab & "City/Country" & vbTab & "Email" & vbTab & "Fax" & vbTab & "Phone")
    End If
    If grdRef.RowData(grdRef.row) > 0 Then
        btnsel(2).enabled = True
    Else
        btnsel(2).enabled = False
    End If
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub grdRef_Click()
Dim txtSQL$

    If IsNumeric(grdRef.RowData(grdRef.row)) Then
        If optRef(1).Value = True Then
            If grdRef.RowData(grdRef.row) > 0 Then
                chkThird.Value = 0
                txtSQL$ = "SELECT supplier_id, name FROM supplier WHERE supplier_id = (SELECT third_party_id FROM supplier WHERE supplier_id = " & grdRef.RowData(grdRef.row) & ")"
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    If RECSET(0).fields(0).Value > 0 Then
                        chkThird.Value = 1
                        lblThird.Caption = RECSET(0).fields(1).Value
                        chkThird.Tag = RECSET(0).fields(0).Value
                    Else
                        chkThird.Value = 0
                        lblThird.Caption = ""
                        chkThird.Tag = 0
                    End If
                End If
            End If
        End If
    End If
End Sub
Private Sub grdRef_DblClick()
    If grdRef.RowData(grdRef.row) > 0 Then
        Call flemnu_Click(2)
    End If
End Sub
Private Sub opt_Click(Index As Integer)
    If Not Loading Then txt.SetFocus
End Sub
Private Sub optRef_Click(Index As Integer)
    'ph mod1398 16.03.2005 Need to allow id to be selected by default
    If opt(7).Value <> True Then
        opt(0).Value = True
    End If
    
    If Index = 0 Then
        opt(1).enabled = True
        opt(2).enabled = True
        opt(3).enabled = False
        opt(4).enabled = True
        opt(5).enabled = True
        opt(6).enabled = True
    Else
        opt(1).enabled = False
        opt(2).enabled = False
        opt(3).enabled = True
        opt(4).enabled = False
        opt(5).enabled = False
        opt(6).enabled = False
    End If
    opt_Click (0)

End Sub
Private Sub txt_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call flemnu_Click(0)
End Sub

