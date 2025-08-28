VERSION 5.00
Begin VB.Form frmAddAir 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Air Contracts"
   ClientHeight    =   5940
   ClientLeft      =   1695
   ClientTop       =   825
   ClientWidth     =   8670
   ForeColor       =   &H80000008&
   Icon            =   "frmAddAir.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   5940
   ScaleWidth      =   8670
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   10
      Left            =   4920
      MaxLength       =   50
      TabIndex        =   58
      Tag             =   "local_contact"
      Text            =   "0"
      Top             =   2520
      Width           =   825
   End
   Begin VB.Frame Frame3 
      Caption         =   "Weekend"
      Height          =   615
      Left            =   840
      TabIndex        =   50
      Top             =   5040
      Width           =   6855
      Begin VB.CheckBox chkWknd 
         Caption         =   "Sat"
         Height          =   255
         Index           =   6
         Left            =   5640
         TabIndex        =   57
         Top             =   240
         Width           =   615
      End
      Begin VB.CheckBox chkWknd 
         Caption         =   "Fri"
         Height          =   255
         Index           =   5
         Left            =   4920
         TabIndex        =   56
         Top             =   240
         Width           =   615
      End
      Begin VB.CheckBox chkWknd 
         Caption         =   "Thu"
         Height          =   255
         Index           =   4
         Left            =   4080
         TabIndex        =   55
         Top             =   240
         Width           =   735
      End
      Begin VB.CheckBox chkWknd 
         Caption         =   "Wed"
         Height          =   255
         Index           =   3
         Left            =   3240
         TabIndex        =   54
         Top             =   240
         Width           =   735
      End
      Begin VB.CheckBox chkWknd 
         Caption         =   "Tue"
         Height          =   255
         Index           =   2
         Left            =   2400
         TabIndex        =   53
         Top             =   240
         Width           =   735
      End
      Begin VB.CheckBox chkWknd 
         Caption         =   "Mon"
         Height          =   255
         Index           =   1
         Left            =   1560
         TabIndex        =   52
         Top             =   240
         Width           =   735
      End
      Begin VB.CheckBox chkWknd 
         Caption         =   "Sun"
         Height          =   255
         Index           =   0
         Left            =   720
         TabIndex        =   51
         Top             =   240
         Width           =   735
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Additional Rates:"
      Height          =   1935
      Left            =   4560
      TabIndex        =   39
      Top             =   3000
      Width           =   3135
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   18
         Left            =   1560
         MaxLength       =   50
         TabIndex        =   47
         Tag             =   "sales_manager"
         Text            =   "0"
         Top             =   1440
         Width           =   1065
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   17
         Left            =   1560
         MaxLength       =   50
         TabIndex        =   45
         Tag             =   "sales_manager"
         Text            =   "0"
         Top             =   1080
         Width           =   1065
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   16
         Left            =   1560
         MaxLength       =   50
         TabIndex        =   43
         Tag             =   "sales_manager"
         Text            =   "0"
         Top             =   720
         Width           =   1065
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   15
         Left            =   1560
         MaxLength       =   50
         TabIndex        =   41
         Tag             =   "sales_manager"
         Text            =   "0"
         Top             =   360
         Width           =   1065
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         Caption         =   "One Way:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   16
         Left            =   600
         TabIndex        =   46
         Tag             =   "10"
         Top             =   1440
         Width           =   855
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         Caption         =   "Infant:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   4
         Left            =   840
         TabIndex        =   44
         Tag             =   "10"
         Top             =   1080
         Width           =   615
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         Caption         =   "Child:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   10
         Left            =   840
         TabIndex        =   42
         Tag             =   "10"
         Top             =   720
         Width           =   615
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         Caption         =   "Weekend:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   15
         Left            =   480
         TabIndex        =   40
         Top             =   360
         Width           =   975
      End
   End
   Begin VB.CheckBox chkSat 
      Alignment       =   1  'Right Justify
      Caption         =   "Sat Required"
      Height          =   255
      Left            =   5520
      TabIndex        =   26
      Top             =   2160
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      Caption         =   "Additional Costs:"
      Height          =   1935
      Left            =   848
      TabIndex        =   32
      Top             =   3000
      Width           =   3135
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   12
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   34
         Tag             =   "address_4"
         Text            =   "0"
         Top             =   480
         Width           =   1065
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   13
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   36
         Tag             =   "web_page"
         Text            =   "0"
         Top             =   840
         Width           =   1065
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   14
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   38
         Tag             =   "general_manager"
         Text            =   "0"
         Top             =   1200
         Width           =   1065
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         Caption         =   "Stopover Fees:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   13
         Left            =   360
         TabIndex        =   35
         Tag             =   "11"
         Top             =   840
         Width           =   1215
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         Caption         =   "Tax:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   11
         Left            =   720
         TabIndex        =   37
         Tag             =   "11"
         Top             =   1200
         Width           =   855
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         Caption         =   "Security Charge:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   21
         Left            =   360
         TabIndex        =   33
         Tag             =   "8"
         Top             =   480
         Width           =   1215
      End
   End
   Begin VB.CommandButton btnopt 
      Caption         =   "..."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Index           =   1
      Left            =   2760
      TabIndex        =   17
      Top             =   1710
      Width           =   375
   End
   Begin VB.ComboBox cmbRule 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   16
      Tag             =   "third_party_id"
      Top             =   1680
      Width           =   1215
   End
   Begin VB.CommandButton btnopt 
      Caption         =   "..."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Index           =   0
      Left            =   2760
      TabIndex        =   10
      Top             =   1380
      Width           =   375
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   1
      Left            =   5880
      MaxLength       =   30
      TabIndex        =   3
      Tag             =   "name"
      Top             =   240
      Width           =   945
   End
   Begin VB.ComboBox cmbDest 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Tag             =   "city_id"
      Top             =   600
      Width           =   3975
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   2
      Left            =   4320
      MaxLength       =   50
      TabIndex        =   12
      Tag             =   "address_1"
      Top             =   1350
      Width           =   1035
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   3
      Left            =   5760
      MaxLength       =   50
      TabIndex        =   14
      Tag             =   "address_2"
      Top             =   1350
      Width           =   1065
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   4
      Left            =   4320
      MaxLength       =   50
      TabIndex        =   19
      Tag             =   "address_3"
      Top             =   1680
      Width           =   825
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   5
      Left            =   5760
      MaxLength       =   20
      TabIndex        =   21
      Tag             =   "phone_1"
      Top             =   1680
      Width           =   1065
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   11
      Left            =   6000
      MaxLength       =   20
      TabIndex        =   31
      Tag             =   "phone_2"
      Text            =   "0"
      Top             =   2520
      Width           =   825
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   7
      Left            =   4320
      MaxLength       =   20
      TabIndex        =   25
      Tag             =   "fax"
      Text            =   "0"
      Top             =   2160
      Width           =   1065
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   6
      Left            =   1440
      MaxLength       =   50
      TabIndex        =   23
      Tag             =   "e_mail"
      Top             =   2160
      Width           =   1905
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   8
      Left            =   1440
      MaxLength       =   135
      TabIndex        =   28
      Tag             =   "comments"
      Text            =   "0"
      Top             =   2520
      Width           =   825
   End
   Begin VB.ComboBox cmbZone 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   9
      Tag             =   "third_party_id"
      Top             =   1320
      Width           =   1215
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   9
      Left            =   2520
      MaxLength       =   255
      TabIndex        =   29
      Tag             =   "voucher_note"
      Text            =   "0"
      Top             =   2520
      Width           =   825
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Save"
      Height          =   375
      Index           =   0
      Left            =   7200
      Style           =   1  'Graphical
      TabIndex        =   48
      Top             =   240
      Width           =   1215
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Cancel"
      Height          =   375
      Index           =   2
      Left            =   7200
      Style           =   1  'Graphical
      TabIndex        =   49
      Top             =   840
      Width           =   1215
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   0
      Left            =   1440
      MaxLength       =   30
      TabIndex        =   1
      Tag             =   "name"
      Top             =   240
      Width           =   3225
   End
   Begin VB.ComboBox cmbSupp 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   1440
      TabIndex        =   7
      Tag             =   "city_id"
      Text            =   "cmbSupp"
      Top             =   960
      Width           =   3975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "Rule:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   19
      Left            =   720
      TabIndex        =   15
      Tag             =   "3"
      Top             =   1680
      Width           =   615
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "Zone:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   18
      Left            =   360
      TabIndex        =   8
      Tag             =   "0"
      Top             =   1320
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "Contract #:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   17
      Left            =   4920
      TabIndex        =   2
      Tag             =   "0"
      Top             =   240
      Width           =   855
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "Type:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   8
      Left            =   5160
      TabIndex        =   20
      Tag             =   "8"
      Top             =   1680
      Width           =   495
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "Min/Max Comm:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   9
      Left            =   120
      TabIndex        =   27
      Tag             =   "9"
      Top             =   2520
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "&Based:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   6
      Left            =   600
      TabIndex        =   22
      Tag             =   "11"
      Top             =   2160
      Width           =   735
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "Markup:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   7
      Left            =   3480
      TabIndex        =   24
      Tag             =   "11"
      Top             =   2160
      Width           =   735
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "Min/Max Days:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   12
      Left            =   3600
      TabIndex        =   30
      Tag             =   "11"
      Top             =   2520
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "Date &Range:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   3240
      TabIndex        =   11
      Tag             =   "1"
      Top             =   1350
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "T&o"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   5400
      TabIndex        =   13
      Tag             =   "2"
      Top             =   1350
      Width           =   255
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "Class:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   3
      Left            =   3600
      TabIndex        =   18
      Tag             =   "3"
      Top             =   1680
      Width           =   615
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "S&upplier:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   14
      Left            =   360
      TabIndex        =   6
      Top             =   960
      Width           =   975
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
      Caption         =   "Destination:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   360
      TabIndex        =   4
      Tag             =   "0"
      Top             =   600
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "Contract &Name:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   5
      Left            =   120
      TabIndex        =   0
      Tag             =   "0"
      Top             =   240
      Width           =   1215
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
      Caption         =   "&Help"
      Index           =   1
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
Attribute VB_Name = "frmAddAir"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.
Dim Loading As Integer

Private Sub btnopt_Click(Index As Integer)

    If Index = 0 Then
        Load frmAddAirZone
        frmAddAirZone.Tag = Me.Tag
        frmAddAirZone.Show vbModal
    ElseIf Index = 1 Then
        Load frmAddAirRule
        frmAddAirRule.Tag = Me.Tag
        frmAddAirRule.Show vbModal
    End If

End Sub

Private Sub btnsel_Click(Index As Integer)

    Call flemnu_Click(Index)

End Sub

Private Sub flemnu_Click(Index As Integer)
Dim txtSql$
Dim i As Integer

    Select Case Index
    Case 0:  'save
        Screen.MousePointer = vbHourglass
        For i = 0 To 18
            Select Case i
            Case 0, 1:

            Case 2, 3:
                If Not IsDate(txtItem(i).Text) Then
                    Call AppCMsgBox("Please enter valid dates for the Date Range.", 48, "Warning ...")
                    txtItem(i).SetFocus
                    Exit Sub
                End If
            Case 4, 5, 6:
                If txtItem(i).Text = "" Then
                    Call AppCMsgBox("Please fill out all fields.", 48, "Warning ...")
                    txtItem(i).SetFocus
                    Exit Sub
                End If
            Case Else:
                If Not IsNumeric(txtItem(i).Text) Then
                    Call AppCMsgBox("Please enter valid numbers for the numeric fields.", 48, "Warning ...")
                    txtItem(i).SetFocus
                    Exit Sub
                End If
            End Select
        Next i
        If cmbZone.ListIndex <= 0 Then
            Call AppCMsgBox("A Zone must be assigned.", 48, "Warning ...")
            Exit Sub
        End If
        
    Case 1:   'dash

    Case 2:   'cancel
        Me.Hide

    End Select
    Screen.MousePointer = vbDefault

End Sub

Private Sub Form_Activate()
Dim i As Integer
Dim Snap() As Recordset
Dim txtSql$
    
    txtItem(1).Text = Me.Tag
    txtItem(0).Enabled = False
    txtItem(1).Enabled = False
    txtSql$ = "SELECT airport_id, air_code + ' - ' + name FROM airport ORDER BY air_code"
    Call LoadBox(gDB(), Snap(), cmbDest, txtSql$, 0)
    cmbDest.ListIndex = 0
    txtSql$ = "SELECT supplier_id, name FROM supplier WHERE supplier_code = 9 ORDER BY name"
    Call LoadBox(gDB(), Snap(), cmbSupp, txtSql$, 0)
    cmbSupp.ListIndex = 0
    txtSql$ = "SELECT DISTINCT zone_id, 'Zone ' + zone_id AS zone FROM contract_air_view1 WHERE contract_id = " & Me.Tag
    Call LoadBox(gDB(), Snap(), cmbZone, txtSql$, 0)
    txtSql$ = "SELECT rule_id, 'Rule ' + rule_id AS rule FROM contract_air_view1 WHERE contract_id = " & Me.Tag
    Call LoadBox_wText(gDB(), Snap(), cmbRule, txtSql$, 0, "[None]")
    cmbRule.ListIndex = 0
    
End Sub

Private Sub Form_Load()

    ReDim Snap(0)
    
    Screen.MousePointer = vbHourglass
    
    'move help menu item to the right
    Call Menu2Right(Me, "&Help")
    
    'assign help file
    App.HelpFile = GetAppName() & gHLPDIR & gHLPFLE
    Me.HelpContextID = 0   'main help screen
    
    'position form
    Loading = True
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


Private Sub txtitem_Change(Index As Integer)

    'only enable save if changes made
    If Loading Then Exit Sub

    flemnu(0).Enabled = True
    btnsel(0).Enabled = True
    
End Sub

Private Sub txtItem_GotFocus(Index As Integer)

    'select text on focus
    txtItem(Index).SelStart = 0
    txtItem(Index).SelLength = Len(txtItem(Index))
    
End Sub
