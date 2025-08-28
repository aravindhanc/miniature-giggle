VERSION 5.00
Begin VB.Form frmAddCredit 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Credit Card Transaction"
   ClientHeight    =   5175
   ClientLeft      =   45
   ClientTop       =   615
   ClientWidth     =   7725
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5175
   ScaleWidth      =   7725
   ShowInTaskbar   =   0   'False
   Begin VB.TextBox txtitem 
      Height          =   255
      Index           =   12
      Left            =   1800
      MaxLength       =   12
      TabIndex        =   3
      Tag             =   "merchantid"
      Top             =   600
      Width           =   2895
   End
   Begin VB.Frame Frame2 
      Height          =   1815
      Left            =   5160
      TabIndex        =   24
      Top             =   240
      Width           =   2415
      Begin VB.TextBox txtitem 
         Height          =   255
         Index           =   7
         Left            =   240
         MaxLength       =   8
         TabIndex        =   30
         Tag             =   "employeeid"
         Top             =   1440
         Width           =   1455
      End
      Begin VB.TextBox txtitem 
         Height          =   255
         Index           =   6
         Left            =   240
         MaxLength       =   10
         TabIndex        =   28
         Tag             =   "folioorticketnumber"
         Top             =   960
         Width           =   1455
      End
      Begin VB.TextBox txtitem 
         Height          =   255
         Index           =   5
         Left            =   240
         MaxLength       =   9
         TabIndex        =   26
         Tag             =   "transactionamount"
         Top             =   480
         Width           =   1455
      End
      Begin VB.Label Lbl 
         Caption         =   "Reservation #:"
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   29
         Top             =   1200
         Width           =   1455
      End
      Begin VB.Label Lbl 
         Caption         =   "Tic&ket Number:"
         Height          =   255
         Index           =   6
         Left            =   120
         TabIndex        =   27
         Top             =   720
         Width           =   1455
      End
      Begin VB.Label Lbl 
         Caption         =   "Transaction A&mount:"
         Height          =   255
         Index           =   9
         Left            =   120
         TabIndex        =   25
         Top             =   240
         Width           =   1575
      End
   End
   Begin VB.ComboBox cmbComp 
      Height          =   315
      Left            =   1800
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   240
      Width           =   2895
   End
   Begin VB.Frame Frame1 
      Height          =   2415
      Left            =   120
      TabIndex        =   10
      Top             =   2040
      Width           =   4815
      Begin VB.TextBox txtitem 
         Height          =   255
         Index           =   3
         Left            =   1440
         MaxLength       =   16
         TabIndex        =   20
         Tag             =   "cardnumber"
         Top             =   1680
         Width           =   3015
      End
      Begin VB.TextBox txtitem 
         Height          =   255
         Index           =   0
         Left            =   1440
         MaxLength       =   26
         TabIndex        =   12
         Tag             =   "cardholder"
         Top             =   240
         Width           =   3015
      End
      Begin VB.TextBox txtitem 
         Height          =   255
         Index           =   1
         Left            =   1440
         MaxLength       =   20
         TabIndex        =   14
         Tag             =   "cardholderaddress"
         Top             =   600
         Width           =   3015
      End
      Begin VB.TextBox txtitem 
         Height          =   255
         Index           =   4
         Left            =   1440
         MaxLength       =   4
         TabIndex        =   22
         Tag             =   "expirationdate"
         Top             =   2040
         Width           =   1455
      End
      Begin VB.ComboBox cmbCardType 
         Height          =   315
         Left            =   1440
         Style           =   2  'Dropdown List
         TabIndex        =   18
         Tag             =   "cardtype"
         Top             =   1320
         Width           =   2415
      End
      Begin VB.TextBox txtitem 
         Height          =   255
         Index           =   2
         Left            =   1440
         MaxLength       =   9
         TabIndex        =   16
         Tag             =   "cardholderzip"
         Top             =   960
         Width           =   1455
      End
      Begin VB.Label lblFmt 
         Caption         =   "MMYY"
         Height          =   255
         Index           =   0
         Left            =   3000
         TabIndex        =   23
         Top             =   2040
         Width           =   975
      End
      Begin VB.Label Lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Card &Number:"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   19
         Top             =   1680
         Width           =   1215
      End
      Begin VB.Label Lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Card Ho&lder:"
         Height          =   255
         Index           =   4
         Left            =   120
         TabIndex        =   11
         Top             =   240
         Width           =   1215
      End
      Begin VB.Label Lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Holder A&ddress:"
         Height          =   255
         Index           =   10
         Left            =   120
         TabIndex        =   13
         Top             =   600
         Width           =   1215
      End
      Begin VB.Label Lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "E&xpiration Date:"
         Height          =   255
         Index           =   12
         Left            =   120
         TabIndex        =   21
         Top             =   2040
         Width           =   1215
      End
      Begin VB.Label Lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Card &Type:"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   17
         Top             =   1320
         Width           =   1215
      End
      Begin VB.Label Lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Zip Code:"
         Height          =   255
         Index           =   15
         Left            =   120
         TabIndex        =   15
         Top             =   960
         Width           =   1215
      End
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   0
      ScaleHeight     =   615
      ScaleWidth      =   7725
      TabIndex        =   42
      Top             =   4560
      Width           =   7725
      Begin VB.CommandButton btnAdm 
         Caption         =   "&Save"
         Height          =   375
         Index           =   0
         Left            =   5040
         TabIndex        =   39
         Top             =   120
         Width           =   1215
      End
      Begin VB.CommandButton btnAdm 
         Caption         =   "&Cancel"
         Height          =   375
         Index           =   2
         Left            =   6360
         TabIndex        =   40
         Top             =   120
         Width           =   1215
      End
   End
   Begin VB.TextBox txtitem 
      Height          =   255
      Index           =   8
      Left            =   1800
      MaxLength       =   6
      TabIndex        =   5
      Tag             =   "transactionopendate"
      Top             =   960
      Width           =   1455
   End
   Begin VB.Frame fme 
      Caption         =   "Preauthorised Transaction"
      Height          =   2055
      Left            =   5160
      TabIndex        =   31
      Top             =   2280
      Width           =   2415
      Begin VB.TextBox txtitem 
         Height          =   255
         Index           =   11
         Left            =   240
         MaxLength       =   6
         TabIndex        =   38
         Tag             =   "approvalcode"
         Top             =   1680
         Width           =   1455
      End
      Begin VB.TextBox txtitem 
         Height          =   255
         Index           =   10
         Left            =   240
         MaxLength       =   6
         TabIndex        =   35
         Tag             =   "transactionauthdate"
         Top             =   1080
         Width           =   1455
      End
      Begin VB.TextBox txtitem 
         Height          =   255
         Index           =   9
         Left            =   240
         MaxLength       =   9
         TabIndex        =   33
         Tag             =   "authorizedamount"
         Top             =   480
         Width           =   1455
      End
      Begin VB.Label lblFmt 
         Caption         =   "MMDDYY"
         Height          =   255
         Index           =   1
         Left            =   1560
         TabIndex        =   36
         Top             =   840
         Width           =   735
      End
      Begin VB.Label Lbl 
         Caption         =   "Appro&val Code:"
         Height          =   255
         Index           =   14
         Left            =   120
         TabIndex        =   37
         Top             =   1440
         Width           =   1455
      End
      Begin VB.Label Lbl 
         Caption         =   "A&uthorisation Date:"
         Height          =   255
         Index           =   13
         Left            =   120
         TabIndex        =   34
         Top             =   840
         Width           =   1455
      End
      Begin VB.Label Lbl 
         Caption         =   "&Authorised Amount:"
         Height          =   255
         Index           =   8
         Left            =   120
         TabIndex        =   32
         Top             =   240
         Width           =   1575
      End
   End
   Begin VB.ComboBox cmbAction 
      Height          =   315
      Left            =   1800
      Style           =   2  'Dropdown List
      TabIndex        =   9
      Tag             =   "actioncode"
      Top             =   1680
      Width           =   2895
   End
   Begin VB.ComboBox cmbStatus 
      Height          =   315
      Left            =   1800
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Tag             =   "transactionstatus"
      Top             =   1320
      Width           =   2895
   End
   Begin VB.Label Lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Merchant ID:"
      Height          =   255
      Index           =   16
      Left            =   240
      TabIndex        =   2
      Top             =   600
      Width           =   1455
   End
   Begin VB.Label Lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Company"
      Height          =   255
      Index           =   7
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   1455
   End
   Begin VB.Label lblFmt 
      Caption         =   "MMDDYY"
      Height          =   255
      Index           =   2
      Left            =   3360
      TabIndex        =   41
      Top             =   960
      Width           =   735
   End
   Begin VB.Label Lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Date &Entered:"
      Height          =   255
      Index           =   5
      Left            =   240
      TabIndex        =   4
      Top             =   960
      Width           =   1455
   End
   Begin VB.Label Lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Act&ion Code:"
      Height          =   255
      Index           =   2
      Left            =   240
      TabIndex        =   8
      Top             =   1680
      Width           =   1455
   End
   Begin VB.Label Lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "T&ransaction Status:"
      Height          =   255
      Index           =   11
      Left            =   240
      TabIndex        =   6
      Top             =   1320
      Width           =   1455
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
End
Attribute VB_Name = "frmAddCredit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Function ValidateCC(ByVal sCC As String) As Boolean
Dim i   As Integer
Dim t1  As Integer
Dim t2  As Integer
Dim t3  As Integer
Dim t4  As Integer
 
    ValidateCC = False
     
    If Right$(sCC, 1) = "X" Then
        ValidateCC = True ' for demos you do not need a valid card if any number ends with X
        Exit Function
    End If
    If Len(sCC) < 13 Then Exit Function
    t1 = Val(Right$(sCC, 1))
    t2 = 0: t3 = 0
     
    For i = Len(sCC) - 1 To 1 Step -1
        t2 = t2 + 1
        t4 = mId(sCC, i, 1)
        If t2 Mod 2 = 0 Then
            t3 = t3 + t4
        Else
            t4 = t4 * 2
            If t4 > 9 Then t3 = t3 + 1 + (t4 - 10)
            If t4 <= 9 Then t3 = t3 + t4
        End If
    Next i
    t2 = t3 + t1
    If (t2 Mod 10 > 0) Or (t2 = 0) Then Exit Function
    ValidateCC = True
    
End Function

Private Sub btnAdm_Click(Index As Integer)

    Call flemnu_Click(Index)
    
End Sub

Private Sub cmbComp_Click()

    Select Case cmbComp.ItemData(cmbComp.ListIndex)
    Case 1, 2:  'Gate 1
        txtItem(12).Text = "000190251903"
        
    Case 3:     'IAT
        txtItem(12).Text = "000190251913"
        
    Case Else
        txtItem(12).Text = ""
        
    End Select
    
End Sub

Private Sub flemnu_Click(Index As Integer)
Const NOQUOTE As Integer = 0
Const QUOTE As Integer = 1
Const RECS As Integer = 16

Dim i As Integer
Dim rcom$
Dim rval&
Dim txtSQL$
Dim vcomma As String

    
    Select Case Index
    Case 0:  'save
        'check data
        If Len(Trim$(txtItem(0).Text)) <= 0 Then
            Call MsgBox("Enter a NAME before Saving.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        
        If IsNumeric(txtItem(7).Text) = False Then
            MsgBox "Please check reservation number", vbOKOnly, GetAppTitle
            Exit Sub
        End If
        
        If InStr(1, txtItem(7).Text, ".") > 0 Or InStr(1, txtItem(7).Text, ",") > 0 Then
            MsgBox "Please check reservation number", vbOKOnly, GetAppTitle
            Exit Sub
        End If
    
        If cmbStatus.ListIndex < 0 Then
            Call MsgBox("Select a Status before Saving.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        
        'Check credit card #
        If Not IsNumeric(Trim$(txtItem(3).Text)) Then
            If MsgBox("The Credit Card # does not appear to be Valid.  Are you sure you want to Save?", vbYesNo, "Confrim") = vbNo Then Exit Sub
        ElseIf ValidateCC(Trim$(txtItem(3).Text)) = False Then
            MsgBox "Invalid Card #.", vbOKOnly, GetAppTitle
            Exit Sub
        End If
        
        txtSQL$ = "SELECT description, start_date FROM lookup, trip_header WHERE type = 'RES CUTOFF' AND id = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND trip_id = " & Val(txtItem(7).Text)
        If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
            If CDate(Format(RECSET(0)("description"), gDateFmt)) > CDate(Format(RECSET(0)("start_date"), gDateFmt)) Then
                Call MsgBox("This Reservation is closed.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
        End If
                
        'setup data entry variables and move data into array
        ReDim svar(RECS) As String     'value of field
        ReDim nvar(RECS) As String   'name of field
        ReDim qvar(RECS) As Integer  'quotes or not
        
        For i = 0 To 12
            nvar(i) = txtItem(i).Tag
            'text (eliminate single quote), date, and type
            svar(i) = FixQuote(Trim$(txtItem(i).Text))
            Select Case i
            Case 0, 1, 2, 3, 4, 6, 7, 8, 10, 11, 12:
                qvar(i) = QUOTE
            Case 5, 9:
                qvar(i) = NOQUOTE
            End Select
        Next i
        
        'status
        nvar(13) = "transactionclosedate"
        qvar(13) = QUOTE
        svar(13) = Trim$(txtItem(8).Text)
        
        'status
        nvar(14) = "status1"
        qvar(14) = NOQUOTE
        svar(14) = cmbStatus.ItemData(cmbStatus.ListIndex)
        
        'card type
        nvar(15) = cmbCardType.Tag
        qvar(15) = QUOTE
        If cmbCardType.ListIndex > -1 Then
            svar(15) = Format(Split(cmbCardType.Text, "-")(0))
        Else
            svar(15) = ""
        End If

        nvar(16) = cmbAction.Tag
        qvar(16) = QUOTE
        If cmbAction.ListIndex = 3 Then
            svar(16) = "A"
        Else
            svar(16) = Format(cmbAction.ItemData(cmbAction.ListIndex))
        End If
        
        If gMODIFY Then
            'build transaction
            txtSQL$ = "UPDATE credit_card SET"
            For i = 0 To RECS
                If i > 0 Then
                    vcomma = ", "
                Else
                    vcomma = " "
                End If
    
                If qvar(i) = QUOTE Then
                    txtSQL$ = txtSQL$ & vcomma & nvar(i) & "= '" & svar(i) & "'"
                Else
                    txtSQL$ = txtSQL$ & vcomma & nvar(i) & "= " & svar(i)
                End If
    
            Next i
            txtSQL$ = txtSQL$ & " WHERE transaction_id = " & Me.Tag
        Else
            'build transaction
            txtSQL$ = "INSERT INTO credit_card ("
            For i = 0 To RECS
                If i > 0 Then
                    txtSQL$ = txtSQL$ & ", " & nvar(i)
                Else
                    txtSQL$ = txtSQL$ & nvar(i)
                End If
            Next i
    
            txtSQL$ = txtSQL$ & ") VALUES ("
            For i = 0 To RECS
                If i > 0 Then
                    vcomma = ", "
                Else
                    vcomma = " "
                End If
    
                If qvar(i) = QUOTE Then
                    txtSQL$ = txtSQL$ & vcomma & "'" & svar(i) & "'"
                Else
                    txtSQL$ = txtSQL$ & vcomma & svar(i)
                End If
            Next i
            txtSQL$ = txtSQL$ & ")"
        End If
        
        'execute transaction
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            Exit Sub
        End If
        gCHANGE = True
        gMODIFY = True
        Call MsgBox("Your data has been successfully Saved.", vbOKOnly, GetAppTitle)
        
    Case 1:   'dash

    Case 2:   'cancel
        'do nothing; exiting anyway

    End Select
    Unload Me
    
End Sub

Private Sub Form_Activate()
Dim txtSQL$
Dim i As Integer

    If gMODIFY = True Then
        txtSQL$ = "SELECT cardholder, cardholderaddress, cardholderzip, cardnumber, expirationdate, transactionamount, folioorticketnumber, employeeid, transactionopendate, authorizedamount, transactionauthdate, approvalcode, transactionstatus, cardtype, actioncode, status1 FROM credit_card WHERE transaction_id= " & Me.Tag
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            For i = 0 To 11
                If Not vb6IsNull(RECSET(0).Fields(i).Value) Then
                    txtItem(i).Text = RECSET(0).Fields(i).Value
                Else
                    txtItem(i).Text = ""
                End If
            Next i
            Call ChooseItem(cmbStatus, RECSET(0)("status1"))
            Call ChooseText_wDash(cmbCardType, RECSET(0)("cardtype"))
            
        End If
    Else
        txtItem(8).Text = Format(Now, "mmddyy")
    End If
    
End Sub

Private Sub Form_Load()
Dim txtSQL$

    txtSQL$ = "SELECT company_code, company_name FROM company ORDER by company_code"
    Call LoadBox_wText(cmbComp, txtSQL, 0, vALL)
    If Val(gCoID) > 0 Then
        Call ChooseItem(cmbComp, CInt(gCoID))
    End If
    
    cmbStatus.clear
    cmbStatus.AddItem "Awaiting Authorization"
    cmbStatus.ItemData(cmbStatus.NewIndex) = 0
    cmbStatus.AddItem "Authorization in Progress"
    cmbStatus.ItemData(cmbStatus.NewIndex) = 1
    cmbStatus.AddItem "Ready for Deposit"
    cmbStatus.ItemData(cmbStatus.NewIndex) = 2
    cmbStatus.AddItem "Declined"
    cmbStatus.ItemData(cmbStatus.NewIndex) = 3
    cmbStatus.ListIndex = 0
    
    txtSQL = "SELECT id, description FROM lookup WHERE type = 'CREDIT CARD' AND id > 0 ORDER BY id"
    Call LoadBox(cmbCardType, txtSQL, 0)
    
    cmbAction.clear
    cmbAction.AddItem "Sale"
    cmbAction.ItemData(cmbAction.NewIndex) = 1
    cmbAction.AddItem "Credit"
    cmbAction.ItemData(cmbAction.NewIndex) = 5
    cmbAction.AddItem "Force"
    cmbAction.ItemData(cmbAction.NewIndex) = 6
    cmbAction.AddItem "Check-out"
    cmbAction.ItemData(cmbAction.NewIndex) = 9
    cmbAction.AddItem "Authorization Only, No Deposit"
    cmbAction.ListIndex = 0
    
End Sub

Private Sub txtitem_Change(Index As Integer)

    If Not gMODIFY Then
        If Index = 8 Then
            txtItem(10).Text = Trim$(txtItem(8).Text)
        End If
        If Index = 5 Then
            txtItem(9).Text = Trim$(txtItem(5).Text)
        End If
    End If
    
End Sub

Private Sub txtItem_GotFocus(Index As Integer)

    'select text on focus
    txtItem(Index).SelStart = 0
    txtItem(Index).SelLength = Len(txtItem(Index))
    
End Sub

Private Sub txtItem_LostFocus(Index As Integer)

    If Index = 5 Or Index = 9 Then
        txtItem(Index).Text = Format(txtItem(Index).Text, "0.00;-0.00")
    End If
    
End Sub
