VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmUserPref 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "User Preferences"
   ClientHeight    =   4710
   ClientLeft      =   150
   ClientTop       =   720
   ClientWidth     =   6255
   Icon            =   "frmUserPref.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4710
   ScaleWidth      =   6255
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   0
      ScaleHeight     =   615
      ScaleWidth      =   6255
      TabIndex        =   29
      Top             =   4095
      Width           =   6255
      Begin VB.CommandButton cmd 
         Caption         =   "&Close"
         Height          =   375
         Index           =   2
         Left            =   4800
         TabIndex        =   26
         Top             =   120
         Width           =   1215
      End
      Begin VB.CommandButton cmd 
         Caption         =   "&Help"
         Height          =   375
         Index           =   3
         Left            =   120
         TabIndex        =   27
         Top             =   120
         Width           =   1215
      End
      Begin VB.CommandButton cmd 
         Caption         =   "&Save"
         Height          =   375
         Index           =   0
         Left            =   3480
         TabIndex        =   25
         Top             =   120
         Width           =   1215
      End
   End
   Begin VB.Frame fra 
      BorderStyle     =   0  'None
      Caption         =   "Payable Defaults"
      Height          =   3255
      Index           =   2
      Left            =   240
      TabIndex        =   28
      Top             =   600
      Width           =   5775
      Begin VB.ComboBox cmbPCurr 
         Height          =   315
         Left            =   960
         Style           =   2  'Dropdown List
         TabIndex        =   41
         Top             =   360
         Width           =   3975
      End
      Begin VB.ComboBox cmbJourP 
         Height          =   315
         Left            =   960
         Style           =   2  'Dropdown List
         TabIndex        =   14
         Top             =   0
         Width           =   4695
      End
      Begin VB.Frame fraAcct 
         Caption         =   "Default Account #'s for the Apply to Field in Payables"
         Height          =   2295
         Index           =   2
         Left            =   0
         TabIndex        =   30
         Top             =   840
         Width           =   4815
         Begin VB.TextBox txtPay 
            Height          =   285
            Index           =   3
            Left            =   2280
            TabIndex        =   34
            Top             =   1800
            Width           =   2415
         End
         Begin VB.TextBox txtPay 
            Height          =   285
            Index           =   1
            Left            =   2280
            TabIndex        =   32
            Top             =   840
            Width           =   2415
         End
         Begin VB.TextBox txtPay 
            Height          =   285
            Index           =   0
            Left            =   2280
            TabIndex        =   31
            Top             =   360
            Width           =   2415
         End
         Begin VB.TextBox txtPay 
            Height          =   285
            Index           =   2
            Left            =   2280
            TabIndex        =   33
            Top             =   1320
            Width           =   2415
         End
         Begin VB.Label lbl 
            Caption         =   "Reservation - Notation:"
            Height          =   255
            Index           =   13
            Left            =   120
            TabIndex        =   38
            Top             =   1800
            Width           =   2055
         End
         Begin VB.Label lbl 
            Caption         =   "Reservation - Refund:"
            Height          =   255
            Index           =   4
            Left            =   120
            TabIndex        =   37
            Top             =   1320
            Width           =   2055
         End
         Begin VB.Label lbl 
            Caption         =   "Reservation - Cost (After Month End Closing):"
            Height          =   495
            Index           =   11
            Left            =   120
            TabIndex        =   36
            Top             =   840
            Width           =   2175
         End
         Begin VB.Label lbl 
            Caption         =   "Reservation - Cost (Before Month End Closing):"
            Height          =   495
            Index           =   3
            Left            =   120
            TabIndex        =   35
            Top             =   360
            Width           =   2055
         End
      End
      Begin VB.Label lbl 
         Caption         =   "Currency:"
         Height          =   255
         Index           =   15
         Left            =   120
         TabIndex        =   42
         Top             =   390
         Width           =   735
      End
      Begin VB.Label lbl 
         Caption         =   "Journal:"
         Height          =   255
         Index           =   9
         Left            =   120
         TabIndex        =   13
         Top             =   0
         Width           =   615
      End
   End
   Begin VB.Frame fra 
      BorderStyle     =   0  'None
      Caption         =   "Disbursement Defaults"
      Height          =   3255
      Index           =   3
      Left            =   240
      TabIndex        =   15
      Top             =   600
      Width           =   5775
      Begin VB.ComboBox cmbDCurr 
         Height          =   315
         Left            =   960
         Style           =   2  'Dropdown List
         TabIndex        =   43
         Top             =   480
         Width           =   3975
      End
      Begin VB.Frame fraAcct 
         Caption         =   "Default Account #'s for the Apply to Field in Disbursements"
         Height          =   2055
         Index           =   3
         Left            =   0
         TabIndex        =   18
         Top             =   960
         Width           =   4815
         Begin VB.TextBox txtDisb 
            Height          =   285
            Index           =   0
            Left            =   2280
            TabIndex        =   20
            Top             =   360
            Width           =   2415
         End
         Begin VB.TextBox txtDisb 
            Height          =   285
            Index           =   1
            Left            =   2280
            TabIndex        =   22
            Top             =   960
            Width           =   2415
         End
         Begin VB.TextBox txtDisb 
            Height          =   285
            Index           =   2
            Left            =   2280
            TabIndex        =   24
            Top             =   1560
            Width           =   2415
         End
         Begin VB.Label lbl 
            Caption         =   "Reservation - Cost:"
            Height          =   255
            Index           =   5
            Left            =   120
            TabIndex        =   19
            Top             =   360
            Width           =   2055
         End
         Begin VB.Label lbl 
            Caption         =   "Open Item:"
            Height          =   255
            Index           =   6
            Left            =   120
            TabIndex        =   23
            Top             =   1560
            Width           =   1935
         End
         Begin VB.Label lbl 
            Caption         =   "Reservation - Refund:"
            Height          =   255
            Index           =   7
            Left            =   120
            TabIndex        =   21
            Top             =   960
            Width           =   2055
         End
      End
      Begin VB.ComboBox cmbJourD 
         Height          =   315
         Left            =   960
         Style           =   2  'Dropdown List
         TabIndex        =   17
         Top             =   0
         Width           =   4575
      End
      Begin VB.Label lbl 
         Caption         =   "Currency:"
         Height          =   255
         Index           =   16
         Left            =   120
         TabIndex        =   44
         Top             =   510
         Width           =   735
      End
      Begin VB.Label lbl 
         Caption         =   "Journal:"
         Height          =   255
         Index           =   10
         Left            =   120
         TabIndex        =   16
         Top             =   30
         Width           =   615
      End
   End
   Begin MSComctlLib.TabStrip tabPref 
      Height          =   3855
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   6015
      _ExtentX        =   10610
      _ExtentY        =   6800
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   3
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Receivables"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Payables"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Disbursements"
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin VB.Frame fra 
      BorderStyle     =   0  'None
      Caption         =   "Receivable Defaults"
      Height          =   3255
      Index           =   1
      Left            =   240
      TabIndex        =   1
      Top             =   600
      Width           =   5655
      Begin VB.ComboBox cmbRCurr 
         Height          =   315
         Left            =   840
         Style           =   2  'Dropdown List
         TabIndex        =   40
         Top             =   360
         Width           =   3975
      End
      Begin VB.Frame fraAcct 
         Caption         =   "Default Account #'s for the Apply to Field in Receivables"
         Height          =   2055
         Index           =   1
         Left            =   0
         TabIndex        =   4
         Top             =   960
         Width           =   4815
         Begin VB.TextBox txtRec 
            Height          =   285
            Index           =   3
            Left            =   2280
            TabIndex        =   11
            Top             =   1560
            Width           =   2415
         End
         Begin VB.TextBox txtRec 
            Height          =   285
            Index           =   2
            Left            =   2280
            TabIndex        =   9
            Top             =   1080
            Width           =   2415
         End
         Begin VB.TextBox txtRec 
            Height          =   285
            Index           =   1
            Left            =   2280
            TabIndex        =   7
            Top             =   720
            Width           =   2415
         End
         Begin VB.TextBox txtRec 
            Height          =   285
            Index           =   0
            Left            =   2280
            TabIndex        =   6
            Top             =   360
            Width           =   2415
         End
         Begin VB.Label lbl 
            Caption         =   "Reservation - Supplier Refund:"
            Height          =   495
            Index           =   14
            Left            =   120
            TabIndex        =   10
            Top             =   1080
            Width           =   1815
         End
         Begin VB.Label lbl 
            Caption         =   "Reservation - Notation:"
            Height          =   255
            Index           =   12
            Left            =   120
            TabIndex        =   8
            Top             =   720
            Width           =   1815
         End
         Begin VB.Label lbl 
            Caption         =   "Reservation - Payment:"
            Height          =   255
            Index           =   1
            Left            =   120
            TabIndex        =   5
            Top             =   360
            Width           =   1815
         End
         Begin VB.Label lbl 
            Caption         =   "Open Item:"
            Height          =   255
            Index           =   2
            Left            =   120
            TabIndex        =   12
            Top             =   1560
            Width           =   1815
         End
      End
      Begin VB.ComboBox cmbJourR 
         Height          =   315
         Left            =   840
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   0
         Width           =   4695
      End
      Begin VB.Label lbl 
         Caption         =   "Currency:"
         Height          =   255
         Index           =   0
         Left            =   0
         TabIndex        =   39
         Top             =   390
         Width           =   735
      End
      Begin VB.Label lbl 
         Caption         =   "Journal:"
         Height          =   255
         Index           =   8
         Left            =   120
         TabIndex        =   2
         Top             =   30
         Width           =   615
      End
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
Attribute VB_Name = "frmUserPref"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Boolean
Const expectedItemCount     As Integer = 16

Private Sub cmbDCurr_Click()
    If Not Loading Then
        flemnu(0).enabled = True
        cmd(0).enabled = True
    End If
End Sub
Private Sub cmbJourD_Click()
    If Not Loading Then
        flemnu(0).enabled = True
        cmd(0).enabled = True
    End If
End Sub
Private Sub cmbJourP_Click()
    If Not Loading Then
        flemnu(0).enabled = True
        cmd(0).enabled = True
    End If
End Sub
Private Sub cmbJourR_Click()
    If Not Loading Then
        flemnu(0).enabled = True
        cmd(0).enabled = True
    End If
End Sub
Private Sub cmbPCurr_Click()
    If Not Loading Then
        flemnu(0).enabled = True
        cmd(0).enabled = True
    End If
End Sub
Private Sub cmbRCurr_Click()
    If Not Loading Then
        flemnu(0).enabled = True
        cmd(0).enabled = True
    End If
End Sub
Private Sub cmd_Click(Index As Integer)
    Call flemnu_Click(Index)
End Sub
Private Sub flemnu_Click(Index As Integer)
    
    Dim acct_defaults   As String
    Dim txtSQL          As String
    Dim i               As Integer
    
    Select Case Index
    Case 0: 'save
    
        If cmbJourR.ListIndex <= -1 Then
            Call MsgBox("Select AR Journal", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        If cmbJourP.ListIndex <= -1 Then
            Call MsgBox("Select AP Journal", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        If cmbJourD.ListIndex <= -1 Then
            Call MsgBox("Select Disbursement Journal", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        'Give every item a default value if it is blank
        For i = Me.txtRec.lbound To Me.txtRec.UBound
            If CalcLen(Me.txtRec(i).Text) < 1 Then
                Me.txtRec(i).Text = "1"
            Else
                Me.txtRec(i).Text = Trim$(Me.txtRec(i).Text)
            End If
        Next i
        For i = Me.txtPay.lbound To Me.txtPay.UBound
            If CalcLen(Me.txtPay(i).Text) < 1 Then
                Me.txtPay(i).Text = "1"
            Else
                Me.txtPay(i).Text = Trim$(Me.txtPay(i).Text)
            End If
        Next i
        For i = Me.txtDisb.lbound To Me.txtDisb.UBound
            If CalcLen(Me.txtDisb(i).Text) < 1 Then
                Me.txtDisb(i).Text = "1"
            Else
                Me.txtDisb(i).Text = Trim$(Me.txtDisb(i).Text)
            End If
        Next i
    
        'NB : MUST BE SAVED IN THIS ORDER.
        'ADD NEW VALUES TO THE END
        
        'Save A/R Journal
        acct_defaults = Trim$(Left(cmbJourR.Text, InStr(cmbJourR.Text, "-") - 1)) & ","
        gARJour = Trim(Left(cmbJourR.Text, InStr(cmbJourR.Text, "-") - 1))
        
        'Save A/R Reservation Payment
        acct_defaults = acct_defaults & txtRec(0).Text & ","
        gARPayment = Trim(txtRec(0).Text)
        
        'Save A/R Reservation Notation
        acct_defaults = acct_defaults & txtRec(1).Text & ","
        gARResNot = Trim(txtRec(1).Text)
        
        'Save A/R Reservation Supplier Refund
        acct_defaults = acct_defaults & txtRec(2).Text & ","
        gARSupRef = txtRec(2).Text
        
        'Save A/R Open Item
        acct_defaults = acct_defaults & txtRec(3).Text & ","
        gAROpen = txtRec(3).Text
        
        'Save A/P Journal
        acct_defaults = acct_defaults & Trim$(Left$(cmbJourP.Text, InStr(cmbJourP.Text, "-") - 1)) & ","
        gAPJour = Trim$(Left$(cmbJourP.Text, InStr(cmbJourP.Text, "-") - 1))
        
        'Save A/P Cost Before Month End Closing
        acct_defaults = acct_defaults & txtPay(0).Text & ","
        gAPCostBM = txtPay(0).Text
        
        'Save A/P Cost After Month End Closing
        acct_defaults = acct_defaults & txtPay(1).Text & ","
        gAPCostAM = txtPay(1).Text
        
        'Save A/P Reservation Refund
        acct_defaults = acct_defaults & txtPay(2).Text & ","
        gAPRefund = txtPay(2).Text
        
        'Save A/P Reservation Notation
        acct_defaults = acct_defaults & txtPay(3).Text & ","
        gAPResNot = txtPay(3).Text
        
        'Save Disb Journal
        acct_defaults = acct_defaults & Trim$(Left$(cmbJourD.Text, InStr(cmbJourD.Text, "-") - 1)) & ","
        gDSBJour = Trim$(Left$(cmbJourD.Text, InStr(cmbJourD.Text, "-") - 1))
        
        'Save Disb Cost
        acct_defaults = acct_defaults & txtDisb(0).Text & ","
        gDSBCost = txtDisb(0).Text
        
        'Save Disb Refund
        acct_defaults = acct_defaults & txtDisb(1).Text & ","
        gDSBRefund = txtDisb(1).Text
        
        'Save Disb Open
        acct_defaults = acct_defaults & txtDisb(2).Text & ","
        gDSBOpen = txtDisb(2).Text
            
        'Save A/R Currency
        acct_defaults = acct_defaults & Trim$(Left$(cmbRCurr.Text, InStr(cmbRCurr.Text, "-") - 1)) & ","
        gARCurr = Trim$(Left$(cmbRCurr.Text, InStr(cmbRCurr.Text, "-") - 1))
        
        'Save A/P Currency
        acct_defaults = acct_defaults & Trim$(Left$(cmbPCurr.Text, InStr(cmbPCurr.Text, "-") - 1)) & ","
        gAPCurr = Trim$(Left$(cmbPCurr.Text, InStr(cmbPCurr.Text, "-") - 1))
            
        'Save Disb Currency
        acct_defaults = acct_defaults & Trim$(Left$(cmbDCurr.Text, InStr(cmbDCurr.Text, "-") - 1))
        gDSBCurr = Trim$(Left$(cmbDCurr.Text, InStr(cmbDCurr.Text, "-") - 1))
            
        txtSQL$ = "UPDATE users SET acct_defaults = '" & Trim(acct_defaults) & "' WHERE usr_id = '" & FixQuote(gUSRID) & "'"
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            MsgBox "Your Settings could not be saved!", vbOKOnly + vbCritical, GetAppTitle
            Exit Sub
        Else
           MsgBox "Your Settings have been Successfully Saved.", vbOKOnly + vbInformation, GetAppTitle
        End If
    End Select
    
    Unload Me
    
End Sub
Private Sub Form_Load()

    Dim txtSQL          As String
    Dim acctDefault()   As String
    Dim nItems          As Integer
    Dim i               As Integer
    
    Loading = True
    'Initialise all list boxes and text boxes
    txtSQL = "SELECT 0, journal_code + '-' + description FROM journal WHERE company_code = " & gCoID & " AND type = 'R' ORDER by journal_code"
    txtSQL = txtSQL & "; SELECT 0, journal_code + '-' + description FROM journal WHERE company_code = " & gCoID & " AND type = 'P' ORDER by journal_code"
    txtSQL = txtSQL & "; SELECT 0, journal_code + '-' + description FROM journal WHERE company_code = " & gCoID & " AND type = 'D' ORDER by journal_code"
    txtSQL = txtSQL & "; SELECT DISTINCT 0, currency_code + ' - ' + description FROM curr ORDER by currency_code + ' - ' + description"
    txtSQL = txtSQL & "; SELECT DISTINCT 0, currency_code + ' - ' + description FROM curr ORDER by currency_code + ' - ' + description"
    txtSQL = txtSQL & "; SELECT DISTINCT 0, currency_code + ' - ' + description FROM curr ORDER by currency_code + ' - ' + description"
    Call LoadBox(cmbJourR, txtSQL, 0)
    Call LoadBox2(cmbJourP, RECSET(4).NextRecordset, 0)
    Call LoadBox2(cmbJourD, RECSET(4).NextRecordset, 0)
    Call LoadBox2(cmbRCurr, RECSET(4).NextRecordset, 0)
    Call LoadBox2(cmbPCurr, RECSET(4).NextRecordset, 0)
    Call LoadBox2(cmbDCurr, RECSET(4).NextRecordset, 0)
    
    txtRec(0).Text = ""
    txtRec(1).Text = ""
    txtRec(2).Text = ""
    txtRec(3).Text = ""
    txtPay(0).Text = ""
    txtPay(1).Text = ""
    txtPay(2).Text = ""
    txtPay(3).Text = ""
    txtDisb(0).Text = ""
    txtDisb(1).Text = ""
    txtDisb(2).Text = ""

    txtSQL = "SELECT acct_defaults FROM users WHERE usr_id = '" & FixQuote(Trim(gUSRID)) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        'If user has defaults setup
        If Trim(RECSET(0)("acct_defaults")) > "" Then
            'Create an array of the entries
            acctDefault = Split(Trim(RECSET(0)("acct_defaults")), ",")
            
            nItems = UBound(acctDefault)
            If nItems < expectedItemCount Then
                ReDim Preserve acctDefault(expectedItemCount)
                For i = nItems + 1 To expectedItemCount
                    acctDefault(i) = ""
                Next i
            End If
            
            'NB : ADD NEW VALUES TO THE END
            Call ChooseText_wDash(cmbJourR, acctDefault(0))
            txtRec(0).Text = acctDefault(1)
            txtRec(1).Text = acctDefault(2)
            txtRec(2).Text = acctDefault(3)
            txtRec(3).Text = acctDefault(4)
            Call ChooseText_wDash(cmbJourP, acctDefault(5))
            txtPay(0).Text = acctDefault(6)
            txtPay(1).Text = acctDefault(7)
            txtPay(2).Text = acctDefault(8)
            txtPay(3).Text = acctDefault(9)
            Call ChooseText_wDash(cmbJourD, acctDefault(10))
            txtDisb(0).Text = acctDefault(11)
            txtDisb(1).Text = acctDefault(12)
            txtDisb(2).Text = acctDefault(13)
            Call ChooseText_wDash(cmbRCurr, acctDefault(14))
            Call ChooseText_wDash(cmbPCurr, acctDefault(15))
            Call ChooseText_wDash(cmbDCurr, acctDefault(16))
        End If
    End If
    
    fra(1).ZOrder 0
    fra(1).enabled = True
    fra(2).enabled = False
    fra(3).enabled = False
    
    flemnu(0).enabled = False
    cmd(0).enabled = False
    
    Loading = False
    
End Sub
Private Sub tabPref_Click()
Dim i As Integer
    For i = 1 To tabPref.tabs.Count
        If i = tabPref.SelectedItem.Index Then
            fra(i).enabled = True
            fra(i).ZOrder 0
        Else
            fra(i).enabled = False
            fra(i).ZOrder 1
        End If
    Next i
End Sub
Private Sub txtDisb_Change(Index As Integer)
    If Not Loading Then
        flemnu(0).enabled = True
        cmd(0).enabled = True
    End If
End Sub
Private Sub txtPay_Change(Index As Integer)
    If Not Loading Then
        flemnu(0).enabled = True
        cmd(0).enabled = True
    End If
End Sub
Private Sub txtRec_Change(Index As Integer)
    If Not Loading Then
        flemnu(0).enabled = True
        cmd(0).enabled = True
    End If
End Sub
