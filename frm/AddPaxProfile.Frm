VERSION 5.00
Begin VB.Form frmAddPaxProfile 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Passenger Profile"
   ClientHeight    =   4125
   ClientLeft      =   1320
   ClientTop       =   2085
   ClientWidth     =   8130
   ForeColor       =   &H80000008&
   Icon            =   "AddPaxProfile.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   4125
   ScaleWidth      =   8130
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   3855
      Left            =   120
      TabIndex        =   9
      Top             =   120
      Width           =   5055
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   2
         Left            =   1440
         MaxLength       =   50
         TabIndex        =   19
         Tag             =   "address_1"
         Top             =   1200
         Width           =   3465
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   3
         Left            =   1440
         MaxLength       =   50
         TabIndex        =   18
         Tag             =   "address_2"
         Top             =   1560
         Width           =   3465
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   4
         Left            =   1440
         MaxLength       =   30
         TabIndex        =   17
         Tag             =   "city"
         Top             =   1920
         Width           =   3465
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   5
         Left            =   1440
         MaxLength       =   2
         TabIndex        =   16
         Tag             =   "state"
         Top             =   2280
         Width           =   465
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   6
         Left            =   1920
         MaxLength       =   10
         TabIndex        =   15
         Tag             =   "zip"
         Top             =   2280
         Width           =   1425
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   7
         Left            =   1440
         MaxLength       =   50
         TabIndex        =   14
         Tag             =   "country"
         Top             =   2640
         Width           =   3465
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   8
         Left            =   1440
         MaxLength       =   20
         TabIndex        =   13
         Tag             =   "phone_1"
         Top             =   3000
         Width           =   2145
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   9
         Left            =   1440
         MaxLength       =   80
         TabIndex        =   12
         Tag             =   "e_mail"
         Top             =   3360
         Width           =   3465
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   10
         Left            =   1440
         MaxLength       =   30
         TabIndex        =   11
         Tag             =   "trip_id"
         Top             =   360
         Width           =   1425
      End
      Begin VB.ComboBox cmbname 
         Height          =   315
         Left            =   1440
         TabIndex        =   10
         Top             =   840
         Width           =   3495
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "&Last/First Name:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   27
         Top             =   840
         Width           =   1215
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "&Address:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   2
         Left            =   480
         TabIndex        =   26
         Top             =   1200
         Width           =   855
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "&City:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   3
         Left            =   960
         TabIndex        =   25
         Top             =   1920
         Width           =   375
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "&State/Zip:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   4
         Left            =   360
         TabIndex        =   24
         Top             =   2280
         Width           =   975
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "C&ountry:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   6
         Left            =   360
         TabIndex        =   23
         Top             =   2640
         Width           =   975
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "&Phone:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   7
         Left            =   600
         TabIndex        =   22
         Top             =   3000
         Width           =   735
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "&Email:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   8
         Left            =   600
         TabIndex        =   21
         Top             =   3360
         Width           =   735
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "Res #:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   5
         Left            =   360
         TabIndex        =   20
         Top             =   360
         Width           =   975
      End
   End
   Begin VB.CommandButton btnSel 
      Caption         =   "Cancel"
      Height          =   375
      Index           =   2
      Left            =   6720
      TabIndex        =   8
      Top             =   3480
      Width           =   1215
   End
   Begin VB.CommandButton btnSel 
      Caption         =   "Save"
      Height          =   375
      Index           =   0
      Left            =   5400
      TabIndex        =   7
      Top             =   3480
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Caption         =   "Passenger &Recommend:"
      Height          =   615
      Left            =   5280
      TabIndex        =   0
      Top             =   120
      Width           =   2655
      Begin VB.OptionButton optrec 
         Caption         =   "Yes"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   1
         Top             =   240
         Value           =   -1  'True
         Width           =   855
      End
      Begin VB.OptionButton optrec 
         Caption         =   "No"
         Height          =   255
         Index           =   1
         Left            =   1440
         TabIndex        =   2
         Top             =   240
         Width           =   855
      End
   End
   Begin VB.ComboBox cmbBro 
      Height          =   315
      Left            =   5280
      Style           =   2  'Dropdown List
      TabIndex        =   6
      Top             =   2040
      Width           =   2655
   End
   Begin VB.ComboBox cmbCnty 
      Height          =   315
      Left            =   5280
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   1320
      Width           =   2655
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "Send &Brochure to Passenger:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   11
      Left            =   5280
      TabIndex        =   5
      Top             =   1800
      Width           =   2655
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "Future &Dest:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   10
      Left            =   5280
      TabIndex        =   3
      Top             =   1080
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
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Cancel"
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmAddPaxProfile"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.

Private Loading As Integer

Private Sub btnsel_Click(Index As Integer)
    Call flemnu_Click(Index)
End Sub


Private Sub cmbname_Validate(Cancel As Boolean)
Dim txtSQL$
Dim MyValue As String
Dim cib     As New clsInputBox
Dim m       As VbMsgBoxResult


    If Len(Trim$(cmbname.Text)) <= 0 Then Exit Sub
    If Len(Trim$(cmbname.Text)) > 0 Then
        If InStr(1, cmbname.Text, "/") = 0 Then
           Call MsgBox("Please Enter the Name in lastname/firstname format.", vbExclamation, GetAppTitle)
           Exit Sub
        End If
    End If
    txtSQL = "SELECT distinct trip_id FROM pax_list where last_name like '%" & FixQuote(Split(cmbname.Text, "/")(0)) & "' and  First_name like '%" & FixQuote(Split(cmbname.Text, "/")(1)) & "'"
    If ATTEMPT(4, QUERY, txtSQL, True) > 0 Then
        If RECSET(4).RecordCount > 1 Then
            Do Until RECSET(4).EOF
                MyValue = MyValue & RECSET(4)("trip_id") & ", "
                RECSET(4).MoveNext
            Loop
            MyValue = mId$(MyValue, 1, Len(MyValue) - 2)
            MyValue = "Passenger Name Exists In Res #  " & MyValue
            With cib
                .Initialise
                .BoxCaption = MyValue
                .BoxPromptText = "Select the Reservation #. "
                .BoxDataType = ibxLongInteger
                .ShowDataTypeDescription = False
                .InputBoxValue "", txtItem(10).Text, m
            End With
        Else
            txtItem(10).Text = RECSET(4)("trip_id")
        End If
    End If
End Sub

Private Sub flemnu_Click(Index As Integer)
Const NOQUOTE = 0
Const QUOTE = 1
Const RECS = 14

Dim i As Integer
Dim bro_id As Long
Dim rcom$
Dim txtSQL$
Dim vcomma As String

    gCHANGE = False
    Select Case Index
    Case 0:
        'check data
        If Len(Trim$(cmbname.Text)) <= 0 Then
            Call MsgBox("Enter a last name before Saving.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
               
        'setup data entry variables and move data into array
        ReDim svar(RECS) As String     'value of field
        ReDim nvar(RECS) As String   'name of field
        ReDim qvar(RECS) As Integer  'quotes or not
         
        For i = 2 To 9
            nvar(i) = txtItem(i).Tag
            'text (eliminate single quote), date, and type
            svar(i) = FixQuote(txtItem(i).Text)
            qvar(i) = QUOTE
        Next i
        
        If optrec(0).Value = True Then
            svar(10) = 1
        Else
            svar(10) = 0
        End If
        nvar(0) = "last_name"
        qvar(0) = QUOTE
        svar(0) = FixQuote(Split(cmbname.Text, "/")(0))
        nvar(1) = "first_name"
        qvar(1) = QUOTE
        svar(1) = FixQuote(Split(cmbname.Text, "/")(1))
        nvar(10) = "recommend"
        qvar(10) = NOQUOTE
        If cmbname.ListIndex <> -1 Then
        svar(11) = cmbCnty.ItemData(cmbCnty.ListIndex)
        Else
         svar(11) = 1
        End If
        nvar(11) = "future_dest"
        qvar(11) = NOQUOTE
        
        svar(12) = txtItem(10).Text
        nvar(12) = "trip_id"
        qvar(12) = NOQUOTE
        If cmbname.ListIndex <> -1 Then
        svar(13) = cmbname.ItemData(cmbname.ListIndex)
        Else
         svar(13) = 1
        End If
        nvar(13) = "pax_id"
        qvar(13) = NOQUOTE
            
        svar(14) = Val(Me.Tag)
        nvar(14) = "profile_id"
        qvar(14) = NOQUOTE
        
        If gMODIFY Then
            'build transaction
            txtSQL$ = "UPDATE pax_profile set"
            For i = 0 To RECS - 1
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
            txtSQL$ = txtSQL$ & " WHERE profile_id = " & Val(Me.Tag)
        Else
            Me.Tag = GetId("PASSENGER PROFILE")
            svar(14) = Val(Me.Tag)
            
            'build transaction
            txtSQL$ = "INSERT INTO pax_profile ("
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
        
        If cmbBro.ListIndex > 0 Then
            bro_id = GetId("BROCHURE REQUEST")
            txtSQL$ = "INSERT INTO brochure_request (request_id, request_desc, name, attention, IATA_Number, address_1, address_2, city, state, zip, country, brochure_id, quantity, customer_id, customer_code, company_code) VALUES (" & bro_id & ", '1-" & cmbBro.Text & "', '" & FixQuote(cmbname.Text) & "', '" & FixQuote(txtItem(9).Text) & "', '', '" & FixQuote(txtItem(2).Text) & "', '" & FixQuote(txtItem(3).Text) & "', '" & FixQuote(txtItem(4).Text) & "', '" & FixQuote(txtItem(5).Text) & "', '" & FixQuote(txtItem(6).Text) & "', '" & FixQuote(txtItem(7).Text) & "', '" & FixQuote(cmbBro.Text) & "', 1, 0, 2, " & Val(cmbBro.Tag) & ")"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                Exit Sub
            End If
        End If
        Call MsgBox("Your data has been successfully saved.", vbExclamation, GetAppTitle)
        frmPaxSearch.txt.Text = cmbname.Text
        frmPaxSearch.loadPax
    Case 1:   'dash

    Case 2:   'cancel
        'do nothing; exiting anyway

    End Select

    Unload Me
            
End Sub

Private Sub Form_Activate()
Dim i As Integer
Dim txtSQL$
 
    If gMODIFY Then
        txtSQL$ = "SELECT last_name, first_name, address_1, address_2, city, state, zip, country, phone_1, e_mail, recommend, future_dest FROM pax_profile WHERE trip_id = " & Val(txtItem(10).Text) & " and pax_id = " & Val(lbl(0).Tag) & " AND profile_id = " & Me.Tag
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then    'get value, then reset new value
            For i = 2 To 9
                If vb6IsNull(RECSET(0).fields(i).Value) Then
                    txtItem(i).Text = ""
                Else
                    If RECSET(0).fields(i).Type = adDBTimeStamp Then
                        txtItem(i).Text = Format(RECSET(0).fields(i).Value, gDateFmt)
                    Else
                        txtItem(i).Text = RECSET(0).fields(i).Value
                    End If
                End If
            Next i
            cmbname.AddItem IIf(vb6IsNull(RECSET(0)("last_name")), "", RECSET(0)("last_name")) + "/" + IIf(IsNull(RECSET(0)("first_name")), "", RECSET(0)("first_name"))
            cmbname.ListIndex = 0
            If RECSET(0)("recommend") = 1 Then
                optrec(0).Value = True
            Else
                optrec(1).Value = True
            End If
            Call ChooseItem(cmbCnty, RECSET(0)("future_dest"))
        End If
    ElseIf Val(txtItem(10).Text) > 0 And Val(lbl(0).Tag) > 0 Then
        txtSQL$ = "SELECT pax_id,last_name+' '+first_name FROM pax_profile WHERE trip_id = " & Val(txtItem(10).Text) & " and pax_id = " & Val(lbl(0).Tag)
        Call LoadBox(cmbname, txtSQL, 0)
    End If
    Call loadBro
    Loading = False     'form is loaded and now ready to display
    
End Sub

Private Sub Form_Load()
Dim txtSQL$

    Loading = True
    
    txtSQL$ = "SELECT country_id, country_name FROM country ORDER BY country_name"
    Call LoadBox_wText(cmbCnty, txtSQL$, 0, "[None]")
    
    'txtitem(10).Enabled = False
    
End Sub
Private Sub txtitem_Change(Index As Integer)
    
    If Loading Then Exit Sub
    
    btnSel(0).enabled = True
    
End Sub

Private Sub txtItem_GotFocus(Index As Integer)

    txtItem(Index).SelStart = 0
    txtItem(Index).SelLength = Len(txtItem(Index))
    
End Sub


Private Sub loadBro()
Dim txtSQL$

    cmbBro.clear
    If Val(txtItem(10).Text) > 0 Then
        txtSQL$ = "SELECT company_code FROM trip_header WHERE trip_id = " & txtItem(10).Text
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            cmbBro.Tag = RECSET(0)("company_code")
            txtSQL$ = "SELECT DISTINCT 0, brochure_id FROM brochure_request WHERE request_id = 0 AND company_code = " & RECSET(0)("company_code") & " ORDER BY brochure_id"
            Call LoadBox_wText(cmbBro, txtSQL$, 0, "[None]")
        Else
            cmbBro.AddItem "[None]"
        End If
    Else
        cmbBro.Tag = gCoID
        txtSQL$ = "SELECT DISTINCT 0, brochure_id FROM brochure_request WHERE request_id = 0 ORDER BY brochure_id"
        Call LoadBox_wText(cmbBro, txtSQL$, 0, "[None]")
    End If
    
End Sub

Private Sub txtItem_LostFocus(Index As Integer)

    'If Index = 10 And Val(txtItem(10).Text) > 0 Then
        Call loadBro
    'End If
    
End Sub


Private Sub txtItem_Validate(Index As Integer, Cancel As Boolean)
Dim txtSQL$
'If gMODIFY < 0 Then Exit Sub
    If Index = 10 Then
        txtSQL = "select PAX_ID,last_name +'/'+ first_name as name from pax_list where trip_id=" & Val(txtItem(10).Text)
        Call LoadBox(cmbname, txtSQL$, 0)
   End If
End Sub
