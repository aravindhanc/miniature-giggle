VERSION 5.00
Begin VB.Form frmAddSup1 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Supplier - Billing Details"
   ClientHeight    =   3855
   ClientLeft      =   1695
   ClientTop       =   825
   ClientWidth     =   4875
   ForeColor       =   &H80000008&
   Icon            =   "frmAddsup1.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   3855
   ScaleWidth      =   4875
   ShowInTaskbar   =   0   'False
   Begin VB.TextBox txtItem 
      Height          =   285
      Index           =   3
      Left            =   1200
      TabIndex        =   19
      Tag             =   "bil_address_4"
      Top             =   1680
      Width           =   3465
   End
   Begin VB.TextBox txtTax 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   2
      Left            =   2280
      MaxLength       =   4
      TabIndex        =   15
      Top             =   2760
      Width           =   585
   End
   Begin VB.TextBox txtTax 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   1
      Left            =   1800
      MaxLength       =   2
      TabIndex        =   14
      Top             =   2760
      Width           =   465
   End
   Begin VB.TextBox txtTax 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   0
      Left            =   1200
      MaxLength       =   3
      TabIndex        =   13
      Top             =   2760
      Width           =   585
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   0
      ScaleHeight     =   615
      ScaleWidth      =   4875
      TabIndex        =   16
      Top             =   3240
      Width           =   4875
      Begin VB.CommandButton btnsel 
         Caption         =   "Cancel"
         Height          =   375
         Index           =   2
         Left            =   3600
         Style           =   1  'Graphical
         TabIndex        =   18
         Top             =   120
         Width           =   1215
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "Save"
         Height          =   375
         Index           =   0
         Left            =   2280
         Style           =   1  'Graphical
         TabIndex        =   17
         Top             =   120
         Width           =   1215
      End
      Begin VB.Line Line2 
         BorderColor     =   &H00808080&
         Index           =   3
         X1              =   0
         X2              =   9000
         Y1              =   0
         Y2              =   0
      End
      Begin VB.Line Line2 
         BorderColor     =   &H00FFFFFF&
         Index           =   2
         X1              =   0
         X2              =   9000
         Y1              =   15
         Y2              =   15
      End
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   5
      Left            =   1200
      MaxLength       =   50
      TabIndex        =   1
      Tag             =   "bil_name"
      Top             =   240
      Width           =   3465
   End
   Begin VB.ComboBox cmbCheck 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   1200
      Style           =   2  'Dropdown List
      TabIndex        =   11
      Tag             =   "check_type"
      Top             =   2400
      Width           =   2895
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   0
      Left            =   1200
      MaxLength       =   50
      TabIndex        =   3
      Tag             =   "bil_address_1"
      Top             =   594
      Width           =   3465
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   1
      Left            =   1200
      MaxLength       =   50
      TabIndex        =   5
      Tag             =   "bil_address_2"
      Top             =   978
      Width           =   3465
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   2
      Left            =   1200
      MaxLength       =   50
      TabIndex        =   7
      Tag             =   "bil_address_3"
      Top             =   1320
      Width           =   3465
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   4
      Left            =   1200
      MaxLength       =   10
      TabIndex        =   9
      Tag             =   "bil_address_5"
      Top             =   2040
      Width           =   3465
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "State:"
      Height          =   255
      Left            =   480
      TabIndex        =   20
      Top             =   2040
      Width           =   615
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Tax ID/SS#:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   12
      Top             =   2760
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Billing &Name:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Tag             =   "1"
      Top             =   240
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Cheque T&ype:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   20
      Left            =   0
      TabIndex        =   10
      Top             =   2400
      Width           =   1095
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "C&ountry:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   19
      Left            =   480
      TabIndex        =   6
      Tag             =   "3"
      Top             =   1320
      Width           =   615
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "&Zip:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   18
      Left            =   600
      TabIndex        =   8
      Tag             =   "4"
      Top             =   1680
      Width           =   495
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "&City:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   17
      Left            =   720
      TabIndex        =   4
      Tag             =   "2"
      Top             =   960
      Width           =   375
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "S&treet:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   16
      Left            =   480
      TabIndex        =   2
      Tag             =   "1"
      Top             =   600
      Width           =   615
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   0
      X2              =   9000
      Y1              =   15
      Y2              =   15
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   9000
      Y1              =   0
      Y2              =   0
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
Attribute VB_Name = "frmAddSup1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.

Dim Loading As Integer



Private Sub btnsel_Click(Index As Integer)

    Call flemnu_Click(Index)

End Sub

Private Sub cmbCheck_Click()

    If Loading Then Exit Sub

    flemnu(0).enabled = True
    btnsel(0).enabled = True
    
End Sub

Private Sub flemnu_Click(Index As Integer)
Const NOQUOTE = 0
Const QUOTE = 1
Const RECS = 7  'kc increase count by 1 for state fields

Dim i As Integer
Dim rcom$
Dim rval&
Dim txtSQL$
Dim vcomma As String

    Select Case Index
    Case 0:  'save
        If (Len(txtTax(0).Text) > 0 Or Len(txtTax(1).Text) > 0 Or Len(txtTax(2).Text) > 0) And (Len(txtTax(0).Text) <= 0 Or Len(txtTax(1).Text) <= 0 Or Len(txtTax(2).Text) <= 0) Then
            MsgBox "Please Enter a Tax ID in the form XXX XX XXXX.", vbOKOnly, GetAppTitle
            Exit Sub
        End If
               
        'setup data entry variables and move data into array
        ReDim svar(RECS + 1) As String     'value of field
        ReDim nvar(RECS + 1) As String   'name of field
        ReDim qvar(RECS + 1) As Integer  'quotes or not
        
        For i = 0 To 5  'kc increase count by 1 for state fields
            nvar(i) = txtItem(i).Tag
            'text (eliminate single quote), date, and type
            svar(i) = FixQuote(txtItem(i).Text)
            qvar(i) = QUOTE
        Next i
       
        'check type
        'kc increase indexes by 1 for state fields
        nvar(6) = "check_type"
        qvar(6) = NOQUOTE
        svar(6) = cmbCheck.ListIndex + 1
        
        'check type
        nvar(7) = "tax_id"
        qvar(7) = QUOTE
        If Len(txtTax(0).Text) > 0 Then
            svar(7) = txtTax(0).Text & "-" & txtTax(1).Text & "-" & txtTax(2).Text
        Else
            svar(7) = ""
        End If
        
        'build transaction
        txtSQL$ = "UPDATE supplier SET"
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
        txtSQL$ = txtSQL$ & " WHERE supplier_id = " & Val(Me.Tag)
        
        'execute transaction
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) >= 0 And rval& >= 0 Then
            Call MsgBox("Your data has been successfully Saved.", vbExclamation, GetAppTitle)
        End If
    
    End Select
    Unload Me
    
End Sub

Private Sub Form_Activate()
Dim i As Integer
Dim txtSQL$

    If Loading Then
        
        txtSQL$ = "SELECT bil_address_1, bil_address_2, bil_address_3, bil_address_4, bil_address_5, bil_name, check_type, tax_id FROM supplier WHERE supplier_id = " & Me.Tag 'kc add state field(bil_address_5)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then    'get value, then reset new value
            For i = 0 To 5  'kc increase count by 1 for state fields
                If vb6IsNull(RECSET(0).Fields(i).Value) Then
                    txtItem(i).Text = ""
                Else
                    txtItem(i).Text = RECSET(0).Fields(i).Value
                End If
            Next i
            If Not vb6IsNull(RECSET(0)("check_type")) Then
                cmbCheck.ListIndex = RECSET(0)("check_type") - 1
            Else
                cmbCheck.ListIndex = 0
            End If
            If Not vb6IsNull(RECSET(0)("tax_id")) Then
                If Len(RECSET(0)("tax_id")) = 11 Then
                    txtTax(0).Text = mId(RECSET(0)("tax_id"), 1, 3)
                    txtTax(1).Text = mId(RECSET(0)("tax_id"), 5, 2)
                    txtTax(2).Text = mId(RECSET(0)("tax_id"), 8, 4)
                End If
            End If
        End If
    
        Loading = False     'form is loaded and now ready to display
    End If

End Sub

Private Sub Form_Load()
Dim i As Integer
Dim txtSQL$

    Loading = True

    'setup menu/buttons
    flemnu(0).enabled = False
    btnsel(0).enabled = False

    cmbCheck.AddItem "Ten Items Per Cheque", 0
    cmbCheck.AddItem "One Item Per Cheque", 1
    cmbCheck.AddItem "Summary", 2
    cmbCheck.ListIndex = 0


End Sub
Private Sub txtitem_Change(Index As Integer)

    'only enable save if changes made
    If Loading Then Exit Sub

    flemnu(0).enabled = True
    btnsel(0).enabled = True
    
End Sub

Private Sub txtItem_GotFocus(Index As Integer)

    'select text on focus
    txtItem(Index).SelStart = 0
    txtItem(Index).SelLength = Len(txtItem(Index))
    
End Sub

Private Sub txtItem_LostFocus(Index As Integer)
' Kathrine 22/3/01 force upper case for City and Country fields
    
    If Index = 1 Or Index = 2 Or Index = 4 Then  'kc include state field
        txtItem(Index).Text = UCase$(txtItem(Index).Text)
    End If

End Sub

Private Sub txtTax_GotFocus(Index As Integer)

    'select text on focus
    txtTax(Index).SelStart = 0
    txtTax(Index).SelLength = Len(txtTax(Index))
    
End Sub

Private Sub txtTax_KeyPress(Index As Integer, KeyAscii As Integer)

    'only enable save if changes made
    If Loading Then Exit Sub

    flemnu(0).enabled = True
    btnsel(0).enabled = True
    
End Sub

