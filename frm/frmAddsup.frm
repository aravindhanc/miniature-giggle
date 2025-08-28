VERSION 5.00
Begin VB.Form frmAddSup 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Supplier"
   ClientHeight    =   5730
   ClientLeft      =   1695
   ClientTop       =   825
   ClientWidth     =   8985
   ForeColor       =   &H80000008&
   Icon            =   "frmAddsup.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   5730
   ScaleWidth      =   8985
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   15
      Left            =   2760
      MaxLength       =   30
      TabIndex        =   1
      Tag             =   "0"
      Top             =   360
      Width           =   1305
   End
   Begin VB.CommandButton btnopt 
      Caption         =   "Airline Details ..."
      Height          =   375
      Index           =   2
      Left            =   4680
      TabIndex        =   41
      Top             =   5280
      Width           =   1455
   End
   Begin VB.CommandButton btnopt 
      Caption         =   "Billing Details ..."
      Height          =   375
      Index           =   0
      Left            =   2865
      TabIndex        =   40
      Top             =   5280
      Width           =   1455
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Save"
      Height          =   375
      Index           =   0
      Left            =   7440
      Style           =   1  'Graphical
      TabIndex        =   38
      Top             =   240
      Width           =   1215
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Cancel"
      Height          =   375
      Index           =   3
      Left            =   7440
      Style           =   1  'Graphical
      TabIndex        =   39
      Top             =   840
      Width           =   1215
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   0
      Left            =   2760
      MaxLength       =   30
      TabIndex        =   3
      Tag             =   "name"
      Top             =   720
      Width           =   3705
   End
   Begin VB.Frame Frame1 
      Caption         =   "Supplier Details"
      Height          =   3615
      Left            =   120
      TabIndex        =   6
      Top             =   1560
      Width           =   8655
      Begin VB.CommandButton btnThird 
         Caption         =   "..."
         Height          =   255
         Left            =   5280
         TabIndex        =   37
         Tag             =   "0"
         Top             =   3120
         Width           =   375
      End
      Begin VB.TextBox txtThird 
         BackColor       =   &H00C0C0C0&
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   1680
         TabIndex        =   36
         Tag             =   "third_party_id"
         Text            =   "{None}"
         Top             =   3120
         Width           =   3495
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   450
         Index           =   14
         Left            =   1680
         MaxLength       =   255
         MultiLine       =   -1  'True
         TabIndex        =   34
         Tag             =   "voucher_note"
         Top             =   2640
         Width           =   6705
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   450
         Index           =   13
         Left            =   1680
         MaxLength       =   135
         MultiLine       =   -1  'True
         TabIndex        =   32
         Tag             =   "comments"
         Top             =   2190
         Width           =   6705
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   12
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   30
         Tag             =   "local_contact"
         Top             =   1920
         Width           =   3465
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   11
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   28
         Tag             =   "sales_manager"
         Top             =   1680
         Width           =   3465
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   10
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   26
         Tag             =   "general_manager"
         Top             =   1440
         Width           =   3465
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   9
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   24
         Tag             =   "web_page"
         Top             =   1200
         Width           =   3465
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   8
         Left            =   6360
         MaxLength       =   50
         TabIndex        =   22
         Tag             =   "e_mail"
         Top             =   960
         Width           =   2025
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   7
         Left            =   6360
         MaxLength       =   20
         TabIndex        =   20
         Tag             =   "fax"
         Top             =   720
         Width           =   2025
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   6
         Left            =   6360
         MaxLength       =   20
         TabIndex        =   18
         Tag             =   "phone_2"
         Top             =   480
         Width           =   2025
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   5
         Left            =   6360
         MaxLength       =   20
         TabIndex        =   16
         Tag             =   "phone_1"
         Top             =   240
         Width           =   2025
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   4
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   14
         Tag             =   "address_4"
         Top             =   960
         Width           =   3465
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   3
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   12
         Tag             =   "address_3"
         Top             =   720
         Width           =   3465
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   2
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   10
         Tag             =   "address_2"
         Top             =   480
         Width           =   3465
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   1
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   8
         Tag             =   "address_1"
         Top             =   240
         Width           =   3465
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         Caption         =   "&Voucher Note:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   16
         Left            =   240
         TabIndex        =   33
         Tag             =   "11"
         Top             =   2640
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         Caption         =   "&Third Party Supplier:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   15
         Left            =   120
         TabIndex        =   35
         Top             =   3120
         Width           =   1455
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         Caption         =   "Intl Phone:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   21
         Left            =   5280
         TabIndex        =   17
         Tag             =   "8"
         Top             =   480
         Width           =   975
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         Caption         =   "Zip:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   4
         Left            =   1200
         TabIndex        =   13
         Tag             =   "4"
         Top             =   960
         Width           =   375
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         Caption         =   "Country:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   3
         Left            =   960
         TabIndex        =   11
         Tag             =   "3"
         Top             =   720
         Width           =   615
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         Caption         =   "City:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   2
         Left            =   840
         TabIndex        =   9
         Tag             =   "2"
         Top             =   480
         Width           =   735
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         Caption         =   "Street:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   1
         Left            =   840
         TabIndex        =   7
         Tag             =   "1"
         Top             =   240
         Width           =   735
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         Caption         =   "C&omments:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   12
         Left            =   720
         TabIndex        =   31
         Tag             =   "11"
         Top             =   2160
         Width           =   855
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         Caption         =   "&Local Contact:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   7
         Left            =   360
         TabIndex        =   29
         Tag             =   "11"
         Top             =   1920
         Width           =   1215
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         Caption         =   "&Sales Manager:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   6
         Left            =   360
         TabIndex        =   27
         Tag             =   "11"
         Top             =   1680
         Width           =   1215
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         Caption         =   "&General Manager:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   11
         Left            =   240
         TabIndex        =   25
         Tag             =   "11"
         Top             =   1440
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         Caption         =   "&WEB Page Address:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   13
         Left            =   120
         TabIndex        =   23
         Tag             =   "11"
         Top             =   1200
         Width           =   1455
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         Caption         =   "&E-Mail:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   10
         Left            =   5520
         TabIndex        =   21
         Tag             =   "10"
         Top             =   960
         Width           =   735
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         Caption         =   "FA&X:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   9
         Left            =   5760
         TabIndex        =   19
         Tag             =   "9"
         Top             =   720
         Width           =   495
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         Caption         =   "Local &Phone:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   8
         Left            =   5280
         TabIndex        =   15
         Tag             =   "8"
         Top             =   240
         Width           =   975
      End
   End
   Begin VB.ComboBox cmbCity 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   2760
      TabIndex        =   5
      Tag             =   "city_id"
      Text            =   "cmbCity"
      Top             =   1080
      Width           =   3735
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "Supplier ID #:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   1080
      TabIndex        =   0
      Tag             =   "0"
      Top             =   360
      Width           =   1575
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "&City:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   14
      Left            =   2160
      TabIndex        =   4
      Top             =   1080
      Width           =   495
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
      Index           =   0
      X1              =   0
      X2              =   9000
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "Supplier &Name:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   5
      Left            =   1080
      TabIndex        =   2
      Tag             =   "0"
      Top             =   720
      Width           =   1575
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Save"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "Save &As ..."
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   3
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu optmnu 
         Caption         =   "&Billing Details ..."
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Airline Details ..."
         Index           =   2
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
Attribute VB_Name = "frmAddSup"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.

Dim Loading As Integer



Private Sub btnopt_Click(Index As Integer)

    Call optmnu_Click(Index)
    
End Sub

Private Sub btnsel_Click(Index As Integer)

    Call flemnu_Click(Index)

End Sub


Private Sub btnThird_Click()
Dim tmpChange As Integer

    Load frmFindRefSel
    frmFindRefSel!optRef(0).Enabled = False
    frmFindRefSel!optRef(1).Value = True
    frmFindRefSel.Show vbModal
    
    tmpChange = gCHANGE
    gCHANGE = False
    If gCHANGE Then
        txtThird.Text = frmFindRefSel.grdRef.TextArray(frmFindRefSel.grdRef.Row * frmFindRefSel.grdRef.Cols + 1)
        btnThird.Tag = frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.Row)
    
        Unload frmFindRefSel
    End If
    gCHANGE = tmpChange
        
End Sub

Private Sub cmbCity_Click()

    'only enable save if changes made
    If Loading Then Exit Sub

    flemnu(0).Enabled = True
    btnsel(0).Enabled = True
    If gMODIFY Then
        flemnu(1).Enabled = True
    End If

End Sub


Private Sub cmbCity_LostFocus()
    
    If cmbCity.ListIndex = -1 Then
        cmbCity.SetFocus
        SendKeys "{DOWN}"
    End If
    
End Sub

Private Sub cmbThird_Click()
Dim Snap() As Recordset
Dim txtSQL$

    'only enable save if changes made
    If Loading Then Exit Sub

    flemnu(0).Enabled = True
    btnsel(0).Enabled = True
    If gMODIFY Then
        flemnu(1).Enabled = True
    End If
    If cmbThird.ListIndex > 0 Then
        btnopt(0).Enabled = False
        mnu(1).Enabled = False
    Else
        btnopt(0).Enabled = True
        mnu(1).Enabled = True
    End If
End Sub


Private Sub flemnu_Click(Index As Integer)
Const NOQUOTE = 0
Const QUOTE = 1
Const RECS = 16

Dim i As Integer
Dim rcom$
Dim rval&
Dim Snap() As Recordset
Dim txtSQL$
Dim vcomma As String

    ReDim Snap(0)

    Select Case Index
    Case 0:  'save
        'check data
        If Len(Trim(txtItem(0).Text)) <= 0 Then
            Call AppCMsgBox("Enter a NAME before Saving.", 48, "Please...")
            Exit Sub
        End If
    
        If cmbCity.ListIndex < 0 Then
            Call AppCMsgBox("Select a CITY before Saving.", 48, "Please...")
            Exit Sub
        End If
        
        Screen.MousePointer = vbHourglass
        
        'setup data entry variables and move data into array
        ReDim svar(RECS + 1) As String     'value of field
        ReDim nvar(RECS + 1) As String   'name of field
        ReDim qvar(RECS + 1) As Integer  'quotes or not
        
        For i = 0 To 14
            nvar(i) = txtItem(i).Tag
            'text (eliminate single quote), date, and type
            svar(i) = FixQuote(txtItem(i).Text)
            qvar(i) = QUOTE
        Next i
        
        'codes
        nvar(15) = cmbCity.Tag
        qvar(15) = NOQUOTE
        If cmbCity.ListIndex > -1 Then
            svar(15) = Format(cmbCity.ItemData(cmbCity.ListIndex))
        Else
            svar(15) = Format(0)
        End If

        nvar(16) = txtThird.Tag
        qvar(16) = NOQUOTE
        svar(16) = btnThird.Tag
        
        If gMODIFY Then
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
            txtSQL$ = txtSQL$ & " WHERE supplier_id = " & txtItem(15).Tag
        Else
            txtSQL$ = "SELECT supplier_id, name FROM supplier WHERE name LIKE '" & svar(0) & "%' AND city_id = " & cmbCity.ItemData(cmbCity.ListIndex)
            If ATTEMPT(gDB(), Snap(), QUERY, txtSQL$) > 0 Then
                If fAppCMsgBox("A supplier with a similar name [" & Snap(0).Fields(1).Value & "] is already present in the database. Are you absolutely sure you want to continue ?", 4, "Confirm ...") <> 6 Then
                    Screen.MousePointer = vbDefault
                    Exit Sub
                End If
            End If
        
            rval& = GetID(gDB(), Snap(), "SUPPLIER")
            If rval& Then
                Me.Tag = rval&
                
                svar(17) = Me.Tag
                nvar(17) = "supplier_id"
                qvar(17) = NOQUOTE
                txtItem(15).Text = Me.Tag
                txtItem(15).Tag = Me.Tag
                
                'build transaction
                txtSQL$ = "INSERT INTO supplier ("
                For i = 0 To RECS + 1
                    If i > 0 Then
                        txtSQL$ = txtSQL$ & ", " & nvar(i)
                    Else
                        txtSQL$ = txtSQL$ & nvar(i)
                    End If
                Next i
    
                txtSQL$ = txtSQL$ & ") VALUES ("
                For i = 0 To RECS + 1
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
                        
            Else
                Call AppCMsgBox("Unable to assign an ID.  Your data has NOT been Saved.", 48, "Notice ...")
            End If
                
        End If
        
        'execute transaction
        If ATTEMPT(gDB(), Snap(), TRANSACTION, txtSQL$) >= 0 And rval& >= 0 Then
            gCHANGE = True
            gMODIFY = True
            Call AppCMsgBox("Your data has been successfully Saved.", 48, "Notice ...")

            flemnu(0).Enabled = False
            flemnu(1).Enabled = True
            btnsel(0).Enabled = False
            btnopt(0).Enabled = True
            optmnu(0).Enabled = True
        End If

    Case 1:   'save as
        rcom$ = fGetPrompt("Enter a New Supplier Name:", "Save As ...", "")
        
        If rcom$ <> "" Then
            'set field value
            txtItem(0).Text = rcom$
            
            'set flags and save data
            gMODIFY = False
            Call flemnu_Click(0)   'save option
        End If

    Case 2:   'dash

    Case 3:   'cancel
        'do nothing; exiting anyway
        Me.Hide

    End Select
    Screen.MousePointer = vbDefault
    
End Sub

Private Sub Form_Activate()
Dim i As Integer
Dim Snap() As Recordset
Dim txtSQL$

    ReDim Snap(0)
    
    If Loading Then
        gCHANGE = False
        Screen.MousePointer = vbHourglass
        
        If gMODIFY Then
            flemnu(1).Enabled = True
            txtItem(15).Text = Me.Tag
            txtItem(15).Tag = Me.Tag
            
            txtSQL$ = "SELECT name, address_1, address_2, address_3, address_4, phone_1, phone_2, fax, e_mail, web_page, general_manager, sales_manager, local_contact, comments, voucher_note, city_id, third_party_id FROM supplier WHERE supplier_id = " & Me.Tag
            If ATTEMPT(gDB(), Snap(), QUERY, txtSQL$) > 0 Then    'get value, then reset new value
                For i = 0 To 14
                    If IsNull(Snap(0).Fields(i).Value) Then
                        txtItem(i).Text = ""
                    Else
                        txtItem(i).Text = Snap(0).Fields(i).Value
                    End If
                Next i
                If Not IsNull(Snap(0)("city_id")) Then
                    Call ChooseItem(cmbCity, Snap(0)("city_id"))
                End If
                If Not IsNull(Snap(0)("third_party_id")) Then
                    btnThird.Tag = Snap(0)("third_party_id")
                    txtSQL$ = "SELECT name FROM supplier WHERE supplier_id = " & Snap(0)("third_party_id")
                    If ATTEMPT(gDB(), Snap(), QUERY, txtSQL$) > 0 Then
                        If Not IsNull(Snap(0)("name")) Then
                            txtThird.Text = Snap(0)("name")
                        End If
                    End If
                End If
            End If
        Else
            txtItem(15).Enabled = False
        End If
    
        Screen.MousePointer = vbDefault
        Loading = False     'form is loaded and now ready to display
    End If

End Sub


Private Sub Form_Load()
Dim i As Integer
Dim Snap() As Recordset
Dim txtSQL$

    ReDim Snap(0)
    
    Screen.MousePointer = vbHourglass
    
    'assign help file
    App.HelpFile = GetAppName() & gHLPDIR & gHLPFLE
    Me.HelpContextID = 0   'main help screen
    
    'position form
    Loading = True

    'setup menu/buttons
    For i = 0 To 1
        flemnu(i).Enabled = False
    Next i
    
    btnsel(0).Enabled = False
    btnopt(0).Enabled = False
    optmnu(0).Enabled = False
    
    cmbCity.Clear
    txtSQL$ = "select city_id, city_name from city_view order by city_name"
    Call LoadBox(gDB(), Snap(), cmbCity, txtSQL$, -1)

    Screen.MousePointer = vbDefault

End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
Dim numData&
Dim Tmp&

    'unload help files
    numData& = 0
    Tmp& = WinHelp(hwnd, App.HelpFile, HELP_QUIT, ByVal numData&)

End Sub

Private Sub hlpmnu_Click(Index As Integer)

    Call ShowHELP(Index)

End Sub


Private Sub optmnu_Click(Index As Integer)

    Select Case Index
    Case 0:     'Billing Details
        Load frmAddSup1
        frmAddSup1.Tag = Me.Tag
        frmAddSup1.Caption = frmAddSup1.Caption & " - " & txtItem(0).Text
        frmAddSup1.Show vbModal
    Case 1:     'Dash
        
    Case 2:     'Airline
        If Me.Tag <= 0 Then Exit Sub
        
        Load frmAddAir
        frmAddAir.Tag = Me.Tag
        frmAddAir.Show vbModal
    
    End Select
    
End Sub

Private Sub txtItem_Change(Index As Integer)

    'only enable save if changes made
    If Loading Then Exit Sub

    flemnu(0).Enabled = True
    btnsel(0).Enabled = True
    If gMODIFY Then
        flemnu(1).Enabled = True
    End If
    
End Sub

Private Sub txtItem_GotFocus(Index As Integer)

    'select text on focus
    txtItem(Index).SelStart = 0
    txtItem(Index).SelLength = Len(txtItem(Index))
    
End Sub

Private Sub txtThird_KeyPress(KeyAscii As Integer)

    KeyAscii = 0
    
End Sub


