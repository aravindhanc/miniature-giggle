VERSION 5.00
Begin VB.Form frmAddBrochure 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Brochure Request"
   ClientHeight    =   5790
   ClientLeft      =   45
   ClientTop       =   615
   ClientWidth     =   6405
   Icon            =   "AddBrochure.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5790
   ScaleWidth      =   6405
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fra 
      Height          =   1695
      Left            =   120
      TabIndex        =   26
      Top             =   3960
      Width           =   5895
      Begin VB.CommandButton btnsel 
         Caption         =   "&Add"
         Height          =   375
         Index           =   0
         Left            =   4200
         TabIndex        =   31
         Top             =   840
         Width           =   855
      End
      Begin VB.ListBox lstBrochure 
         Height          =   645
         Left            =   120
         TabIndex        =   30
         Top             =   480
         Width           =   2415
      End
      Begin VB.TextBox txtitem 
         Height          =   285
         Index           =   10
         Left            =   5280
         TabIndex        =   29
         Top             =   480
         Width           =   495
      End
      Begin VB.ComboBox cmbBrochure 
         Height          =   315
         Left            =   3120
         Style           =   2  'Dropdown List
         TabIndex        =   28
         Top             =   480
         Width           =   1935
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "&Delete"
         Height          =   375
         Index           =   1
         Left            =   1680
         TabIndex        =   27
         Top             =   1200
         Width           =   855
      End
      Begin VB.Label Lbl 
         Caption         =   "&QTY:"
         Height          =   255
         Index           =   8
         Left            =   5280
         TabIndex        =   34
         Top             =   240
         Width           =   495
      End
      Begin VB.Label Lbl 
         Caption         =   "List of Brochures:"
         Height          =   255
         Index           =   2
         Left            =   3120
         TabIndex        =   33
         Top             =   240
         Width           =   1455
      End
      Begin VB.Label Lbl 
         Caption         =   "&Brochures Requested:"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   32
         Top             =   240
         Width           =   2535
      End
   End
   Begin VB.ComboBox cmbAdv 
      Height          =   315
      Left            =   1200
      Style           =   2  'Dropdown List
      TabIndex        =   25
      Top             =   3600
      Width           =   3135
   End
   Begin VB.TextBox txtitem 
      Height          =   255
      Index           =   5
      Left            =   1200
      MaxLength       =   50
      TabIndex        =   8
      Top             =   2160
      Width           =   3135
   End
   Begin VB.CommandButton cmbOpt 
      Caption         =   "..."
      Height          =   255
      Left            =   3480
      TabIndex        =   3
      Top             =   480
      Width           =   255
   End
   Begin VB.TextBox txtitem 
      Height          =   255
      Index           =   1
      Left            =   1200
      MaxLength       =   30
      TabIndex        =   4
      Top             =   765
      Width           =   2175
   End
   Begin VB.ComboBox cmbComp 
      Height          =   315
      Left            =   1200
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   120
      Width           =   3015
   End
   Begin VB.TextBox txtitem 
      Height          =   255
      Index           =   9
      Left            =   1200
      MaxLength       =   30
      TabIndex        =   12
      Top             =   3240
      Width           =   3135
   End
   Begin VB.TextBox txtitem 
      Height          =   255
      Index           =   2
      Left            =   1200
      MaxLength       =   8
      TabIndex        =   5
      Top             =   1080
      Width           =   2175
   End
   Begin VB.CommandButton btnAdm 
      Caption         =   "Cancel"
      Height          =   375
      Index           =   2
      Left            =   4800
      TabIndex        =   14
      Top             =   720
      Width           =   1095
   End
   Begin VB.CommandButton btnAdm 
      Caption         =   "Save"
      Height          =   375
      Index           =   0
      Left            =   4800
      TabIndex        =   13
      Top             =   120
      Width           =   1095
   End
   Begin VB.TextBox txtitem 
      Height          =   255
      Index           =   8
      Left            =   1200
      MaxLength       =   10
      TabIndex        =   11
      Top             =   2880
      Width           =   1215
   End
   Begin VB.TextBox txtitem 
      Height          =   255
      Index           =   7
      Left            =   3480
      MaxLength       =   5
      TabIndex        =   10
      Top             =   2520
      Width           =   855
   End
   Begin VB.TextBox txtitem 
      Height          =   255
      Index           =   6
      Left            =   1200
      MaxLength       =   30
      TabIndex        =   9
      Top             =   2520
      Width           =   1695
   End
   Begin VB.TextBox txtitem 
      Height          =   255
      Index           =   4
      Left            =   1200
      MaxLength       =   50
      TabIndex        =   7
      Top             =   1800
      Width           =   3135
   End
   Begin VB.TextBox txtitem 
      Height          =   255
      Index           =   3
      Left            =   1200
      MaxLength       =   50
      TabIndex        =   6
      Top             =   1440
      Width           =   3135
   End
   Begin VB.TextBox txtitem 
      Height          =   255
      Index           =   0
      Left            =   1200
      MaxLength       =   30
      TabIndex        =   2
      Top             =   480
      Width           =   2175
   End
   Begin VB.Label Label1 
      Caption         =   "Advertisement:"
      Height          =   255
      Left            =   0
      TabIndex        =   35
      Top             =   3600
      Width           =   1095
   End
   Begin VB.Label Lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Address &3:"
      Height          =   255
      Index           =   13
      Left            =   240
      TabIndex        =   24
      Top             =   2160
      Width           =   855
   End
   Begin VB.Label Lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Attention:"
      Height          =   255
      Index           =   12
      Left            =   240
      TabIndex        =   16
      Top             =   765
      Width           =   855
   End
   Begin VB.Label Lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Compan&y:"
      Height          =   255
      Index           =   11
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   855
   End
   Begin VB.Label Lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Co&untry:"
      Height          =   255
      Index           =   10
      Left            =   240
      TabIndex        =   23
      Top             =   3240
      Width           =   855
   End
   Begin VB.Label Lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&IATA:"
      Height          =   255
      Index           =   9
      Left            =   240
      TabIndex        =   17
      Top             =   1080
      Width           =   855
   End
   Begin VB.Label Lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Zip Code: "
      Height          =   255
      Index           =   7
      Left            =   240
      TabIndex        =   22
      Top             =   2880
      Width           =   855
   End
   Begin VB.Label Lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "S&tate:"
      Height          =   255
      Index           =   6
      Left            =   2880
      TabIndex        =   21
      Top             =   2520
      Width           =   495
   End
   Begin VB.Label Lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&City: "
      Height          =   255
      Index           =   5
      Left            =   240
      TabIndex        =   20
      Top             =   2520
      Width           =   855
   End
   Begin VB.Label Lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Address &2:"
      Height          =   255
      Index           =   4
      Left            =   240
      TabIndex        =   19
      Top             =   1800
      Width           =   855
   End
   Begin VB.Label Lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Address &1:"
      Height          =   255
      Index           =   3
      Left            =   240
      TabIndex        =   18
      Top             =   1440
      Width           =   855
   End
   Begin VB.Label Lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Name:"
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   15
      Top             =   480
      Width           =   855
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      Index           =   1
      X1              =   0
      X2              =   6600
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      Index           =   0
      X1              =   0
      X2              =   6600
      Y1              =   12
      Y2              =   12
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
         Caption         =   "&Close"
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu optmnu 
         Caption         =   "&Add Request"
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Delete Request"
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Find Customer"
         Index           =   3
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Help"
      Index           =   2
      Begin VB.Menu hlpmnu 
         Caption         =   "&Contents"
         Index           =   0
      End
      Begin VB.Menu hlpmnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu hlpmnu 
         Caption         =   "&About ..."
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmAddBrochure"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim AdvIDStr As String
Dim advID() As String

Private Sub btnAdm_Click(Index As Integer)

    Call flemnu_Click(Index)
    
End Sub

Private Sub btnsel_Click(Index As Integer)

    Call optmnu_Click(Index)
    
End Sub

Private Sub cmbComp_Click()
Dim txtSQL$

    lbl(10).Caption = "Co&untry:"
    
    txtSQL$ = "SELECT 0, brochure_id FROM brochure_request WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND request_id = 0"
    Call LoadBox_wText(cmbBrochure, txtSQL$, -1, "ALL")
    
    
End Sub


Private Sub cmbOpt_Click()

    Call optmnu_Click(3)
    
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$
Dim i       As Integer
Dim ccode   As Integer
Dim desc    As String

    Select Case Index
    Case 0: 'save
        If lstBrochure.ListCount <= 0 Then
            MsgBox ("You must select a brochure.")
            Exit Sub
        End If
        
        If gMODIFY Then
            txtSQL$ = "DELETE FROM brochure_request WHERE request_id = " & Me.Tag
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                Exit Sub
            End If
        Else
            Me.Tag = GetId("BROCHURE REQUEST")
        End If
        desc = ""
        gDB.BeginTrans
        For i = 0 To lstBrochure.ListCount - 1
            If i = 0 Then
                desc = Trim$(Right$(lstBrochure.List(i), Len(lstBrochure.List(i)) - InStr(lstBrochure.List(i), "*"))) & "-" & Left$(lstBrochure.List(i), 3)
            Else
                desc = desc & ", " & Left$(lstBrochure.List(i), 3) & "-" & Trim$(Right$(lstBrochure.List(i), Len(lstBrochure.List(i)) - InStr(lstBrochure.List(i), "*")))
            End If
            If IsNumeric(lbl(0).Tag) Then
                ccode = 1
            Else
                ccode = 2
            End If
            'RJC-MOD#89
            txtSQL$ = "INSERT INTO brochure_request (request_id, name, attention, IATA_Number, address_1, address_2, address_3, city, state, zip, country, brochure_id, quantity, customer_id, company_code, customer_code, creator_id, advertisement_id) VALUES (" & Me.Tag & ", '" & Trim$(txtItem(0).Text) & "', '" & Trim$(txtItem(1).Text) & "', '" & Trim$(txtItem(2).Text) & "', '" & Trim$(txtItem(3).Text) & "', '" & Trim$(txtItem(4).Text) & "', '" & Trim$(txtItem(5).Text) & "', '" & Trim$(txtItem(6).Text) & "', '" & Trim$(txtItem(7).Text) & "', '" & Trim$(txtItem(8).Text) & "', '" & FixQuote(Trim$(txtItem(9).Text)) & "', '" & Left$(lstBrochure.List(i), 3) & "', " & Trim$(Right$(lstBrochure.List(i), Len(lstBrochure.List(i)) - InStr(lstBrochure.List(i), "*"))) & ", " & lbl(0).Tag & ", " & cmbComp.ItemData(cmbComp.ListIndex) & ", " & ccode & ", '" & gUSRID & "', " & cmbAdv.ItemData(cmbAdv.ListIndex) & ")"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
        Next i
        txtSQL$ = "UPDATE brochure_request SET request_desc = '" & desc & "' WHERE request_id = " & Me.Tag
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            gDB.RollbackTrans
            Exit Sub
        End If
        gDB.CommitTrans
        gCHANGE = True
        MsgBox ("Your Data has been Successfully Saved.")
        
    Case 1: 'dash
    
    Case 2: 'Close
    
    End Select
    Unload Me
    
End Sub

Private Sub cmbAdv_Click()
If cmbAdv.ListIndex = 0 Then
    AdvIDStr = "None"
Else
    AdvIDStr = advID(cmbAdv.ListIndex)
End If
End Sub

Private Sub Form_Activate()
Dim txtSQL$
Dim brochure As String
Dim i As Integer

    If gMODIFY = True Then
        txtSQL$ = "SELECT name, attention, IATA_Number, address_1, address_2, address_3, city, state, zip, country, brochure_id, quantity, customer_id, company_code,advertisement_id FROM brochure_request where request_id= " & Me.Tag     'RJC-MOD#89
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            For i = 0 To cmbComp.ListCount - 1
                If RECSET(0)("company_code") = cmbComp.ItemData(i) Then
                    cmbComp.ListIndex = i
                End If
            Next i
            For i = 0 To 9  'RJC-MOD#89
                If Not vb6IsNull(RECSET(0).Fields(i).Value) Then
                    txtItem(i).Text = RECSET(0).Fields(i).Value
                Else
                    txtItem(i).Text = ""
                End If
            Next i
            If Not vb6IsNull(RECSET(0)("customer_id")) Then
                lbl(0).Tag = RECSET(0)("customer_id")
            Else
                lbl(0).Tag = 0
            End If
            Do Until RECSET(0).EOF
                lstBrochure.AddItem RECSET(0)("brochure_id") & " * " & RECSET(0)("quantity")
                RECSET(0).MoveNext
            Loop
            Call ChooseText(cmbAdv, IIf(Len(Trim$(frmBrochure.grdCust.TextMatrix(frmBrochure.grdCust.Row, 11))) <= 0, "{None}", frmBrochure.grdCust.TextMatrix(frmBrochure.grdCust.Row, 11)))
        End If
    End If
    
End Sub

Private Sub Form_Load()
Dim txtSQL$
Dim i%

    cmbComp.clear
    txtSQL$ = "SELECT company_code, company_name FROM company ORDER BY company_code"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        Do Until RECSET(0).EOF
            cmbComp.AddItem RECSET(0)("company_name")
            cmbComp.ItemData(cmbComp.NewIndex) = RECSET(0)("company_code")
            RECSET(0).MoveNext
        Loop
        If cmbComp.ListCount > 0 Then
            cmbComp.ListIndex = 0
        End If
    End If
    
    lbl(0).Tag = 0
    i = 1
    txtSQL = "SELECT advertisement_id, description FROM advertisement WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND '" & Format(Now, gDateFmt) & "' BETWEEN start_date AND end_date"
    If ATTEMPT(1, QUERY, txtSQL, False) > 0 Then
        ReDim advID(RECSET(1).RecordCount + 1)
        cmbAdv.AddItem "{None}"
        Do Until RECSET(1).EOF
            cmbAdv.AddItem RECSET(1)("description")
            advID(i) = RECSET(1)("Advertisement_id")
            RECSET(1).MoveNext
            i = i + 1
        Loop
        cmbAdv.Text = cmbAdv.List(0)
    End If
    
End Sub

Private Sub optmnu_Click(Index As Integer)
Dim txtSQL$
Dim i%
    Select Case Index
    Case 0:     'Add
        'RJC
        If cmbBrochure.ListIndex > -1 And IsNumeric(txtItem(10).Text) Then
            lstBrochure.AddItem cmbBrochure.Text & " * " & txtItem(10).Text
        End If
        
    Case 1:     'Delete
        If lstBrochure.ListIndex > -1 Then
            lstBrochure.RemoveItem (lstBrochure.ListIndex)
        End If
        
    Case 2: 'Dash
    
    Case 3: 'Find Customer
        LoadVBForm frmFindRefSel
        frmFindRefSel!optRef(1).enabled = False
        frmFindRefSel.Show vbModal
        If gCHANGE Then
            'RJC - Bug Fix
            txtSQL$ = "SELECT name, '' as att, IATA_number, address_1, address_2, address_3, city, state, zip, country, agency_status_code FROM customer_view WHERE customer_id = " & frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.Row)
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                For i = 1 To 10     'RJC-MOD#89
                    If Not vb6IsNull(RECSET(0).Fields(i - 1).Value) Then
                        txtItem(i - 1).Text = RECSET(0).Fields(i - 1).Value
                    Else
                        txtItem(i - 1).Text = ""
                    End If
                Next i
                If RECSET(0)("agency_status_code") = 2 Then
                    Call MsgBox("This Customer is Inactive.  Brochure Requests are NOT Allowed.", vbInformation, GetAppTitle)
                    btnAdm(0).enabled = False
                    flemnu(0).enabled = False
                End If
            End If
            Unload frmFindRefSel
            Set frmFindRefSel = Nothing
        End If
        
    End Select
    
End Sub

Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)

    'RJC
    If Index = 7 Then
        KeyAscii = UCaseAscii(KeyAscii)
    End If
    
End Sub
