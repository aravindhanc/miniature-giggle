VERSION 5.00
Begin VB.Form frmRptCustAct 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Reports"
   ClientHeight    =   3660
   ClientLeft      =   60
   ClientTop       =   915
   ClientWidth     =   7395
   ClipControls    =   0   'False
   ForeColor       =   &H00000000&
   Icon            =   "FrmRptCustAct.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   3660
   ScaleWidth      =   7395
   ShowInTaskbar   =   0   'False
   Tag             =   "Company"
   Begin VB.CommandButton cmdTime 
      Caption         =   "..."
      Height          =   300
      Index           =   1
      Left            =   6840
      TabIndex        =   23
      Top             =   2400
      Width           =   300
   End
   Begin VB.CommandButton cmdTime 
      Caption         =   "..."
      Height          =   300
      Index           =   0
      Left            =   5040
      TabIndex        =   22
      Top             =   2400
      Width           =   300
   End
   Begin VB.Frame Frame1 
      Caption         =   "Minimum Criteria"
      Height          =   1215
      Left            =   120
      TabIndex        =   12
      Top             =   1800
      Width           =   3495
      Begin VB.ComboBox cmbMin 
         Height          =   315
         Left            =   240
         Style           =   2  'Dropdown List
         TabIndex        =   13
         Top             =   240
         Width           =   3015
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         DataField       =   "SIC"
         DataSource      =   "DataCtl(0)"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   15
         Text            =   "0"
         Top             =   840
         Width           =   825
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         DataField       =   "SIC"
         DataSource      =   "DataCtl(0)"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   3
         Left            =   1320
         TabIndex        =   17
         Text            =   "0"
         Top             =   840
         Width           =   825
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         DataField       =   "SIC"
         DataSource      =   "DataCtl(0)"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   4
         Left            =   2400
         TabIndex        =   19
         Text            =   "0"
         Top             =   840
         Width           =   825
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "$ Amount:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   14
         Top             =   600
         Width           =   1095
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "# Res:"
         ForeColor       =   &H80000008&
         Height          =   375
         Index           =   1
         Left            =   1200
         TabIndex        =   16
         Top             =   600
         Width           =   1095
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "# Pa&x"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   5
         Left            =   2280
         TabIndex        =   18
         Top             =   600
         Width           =   1095
      End
   End
   Begin VB.ComboBox cmbMrkt 
      Height          =   315
      Left            =   3960
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   1680
      Width           =   3255
   End
   Begin VB.ComboBox cmbStatus 
      Height          =   315
      Left            =   3960
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   1080
      Width           =   3255
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      DataField       =   "SIC"
      DataSource      =   "DataCtl(0)"
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   0
      Left            =   3960
      TabIndex        =   9
      Top             =   2400
      Width           =   1065
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      DataField       =   "SIC"
      DataSource      =   "DataCtl(0)"
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   1
      Left            =   5760
      TabIndex        =   11
      Top             =   2400
      Width           =   1065
   End
   Begin VB.ComboBox cmbComp 
      Height          =   315
      Left            =   3960
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   480
      Width           =   3255
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "&Cancel"
      Height          =   375
      Index           =   2
      Left            =   6000
      Style           =   1  'Graphical
      TabIndex        =   21
      Top             =   3240
      Width           =   1215
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "&Next >>"
      Height          =   375
      Index           =   0
      Left            =   4680
      Style           =   1  'Graphical
      TabIndex        =   20
      Top             =   3240
      Width           =   1215
   End
   Begin VB.ListBox lstRpt 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00000000&
      Height          =   1230
      Left            =   120
      TabIndex        =   1
      Top             =   480
      Width           =   3495
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00808080&
      Index           =   1
      X1              =   0
      X2              =   9360
      Y1              =   3120
      Y2              =   3120
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      Index           =   0
      X1              =   0
      X2              =   9360
      Y1              =   3135
      Y2              =   3135
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "&Market Code:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   8
      Left            =   3960
      TabIndex        =   6
      Top             =   1440
      Width           =   1215
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "&Select a Report"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   7
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   1575
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "&Reservation Status:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   4
      Left            =   3960
      TabIndex        =   4
      Top             =   840
      Width           =   1575
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "&Date Range:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   3960
      TabIndex        =   8
      Top             =   2040
      Width           =   1095
   End
   Begin VB.Label lbl 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "t&o"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   3
      Left            =   5400
      TabIndex        =   10
      Top             =   2400
      Width           =   375
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Com&pany:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   6
      Left            =   3960
      TabIndex        =   2
      Top             =   240
      Width           =   855
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   0
      X2              =   9360
      Y1              =   12
      Y2              =   12
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   9360
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Next ..."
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
Attribute VB_Name = "frmRptCustAct"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.

Dim usr As String

Private Sub cmdMain_Click(Index As Integer)

    Call flemnu_Click(Index)

End Sub

Private Sub cmdTime_Click(Index As Integer)
Dim txt$, tmpdate$

    If Index = 0 Then
        If IsDate(txtItem(0).Text) Then
            tmpdate$ = txtItem(0).Text
        Else
            tmpdate$ = Format(Now, "mmm dd yyyy")
        End If
        txt = fGetDate("Select a Begin Date", tmpdate$)
        If IsDate(txt) Then
            txtItem(0).Text = Format(txt, "mmm dd yyyy")
        End If
    Else
        If IsDate(txtItem(1).Text) Then
            tmpdate$ = txtItem(1).Text
        Else
            tmpdate$ = Format(Now, "mmm dd yyyy")
        End If
        txt = fGetDate("Select an End Date", tmpdate$)
        If IsDate(txt) Then
            txtItem(1).Text = Format(txt, "mmm dd yyyy")
        End If
    End If
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim i As Long
Dim frmTxt$, rval$, iLoc$
Dim stDate As String
Dim endDate As String
Dim x&

    Select Case Index
    Case 0:   'Run report
        frmTxt$ = ""
        
        For i = 0 To 4
            If i = 0 Or i = 1 Then
                If Not IsDate(txtItem(i).Text) Then
                    Call MsgBox("Please enter valid Dates.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
            Else
                If Not IsNumeric(txtItem(i).Text) Then
                    Call MsgBox("Please enter a valid numeric amount.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
            End If
        Next i
        
        'convert date formats to crystal rpts date format
        stDate = "Date(" & Year(txtItem(0).Text) & ", " & Month(txtItem(0).Text) & ", " & day(txtItem(0).Text) & ")"
        endDate = "Date(" & Year(txtItem(1).Text) & ", " & Month(txtItem(1).Text) & ", " & day(txtItem(1).Text) & ")"
        
        Select Case lstRpt.ListIndex
        Case 0:  'Departure Date
            
            frmTxt$ = "{trip_header_view.start_date} in " & stDate & " to " & endDate & ""
            
            If cmbComp.ListIndex > 0 Then
                frmTxt$ = frmTxt$ & " AND {trip_header_view.company_code} = " & cmbComp.ItemData(cmbComp.ListIndex)
            End If
            If cmbMrkt.ListIndex > 0 Then
                frmTxt$ = frmTxt$ & " AND {trip_header_view.market_code} = " & cmbMrkt.ItemData(cmbMrkt.ListIndex)
            End If
            
        Case 1:  'Creation Date
        
            frmTxt$ = "{trip_header_view.date_entered} in " & stDate & " to " & endDate & ""
            
            If cmbComp.ListIndex > 0 Then
                frmTxt$ = frmTxt$ & " AND {trip_header_view.company_code} = " & cmbComp.ItemData(cmbComp.ListIndex)
            End If
            If cmbMrkt.ListIndex > 0 Then
                frmTxt$ = frmTxt$ & " AND {trip_header_view.market_code} = " & cmbMrkt.ItemData(cmbMrkt.ListIndex)
            End If
            
        End Select
            
        Select Case cmbStatus.ListIndex
        Case 0:     'All
        Case 1:     'On Request
            frmTxt$ = frmTxt$ & " AND {trip_header_view.status1} = 'R'"
        Case 2:     'Quoted
            frmTxt$ = frmTxt$ & " AND {trip_header_view.status1} = 'Q'"
        Case 3:     'Operation
            frmTxt$ = frmTxt$ & " AND {trip_header_view.status1} = 'O'"
        Case 4:     'Cancelled
            frmTxt$ = frmTxt$ & " AND {trip_header_view.status1} = 'X'"
        End Select
        LoadVBForm frmRptCust
        frmRptCust.frarpt.Tag = "C"
        frmRptCust.lbl(2).Tag = 1
        frmRptCust.lbl(3).Tag = frmTxt$
        frmRptCust.lbl(6).Tag = lstRpt.ListIndex
        frmRptCust.optRpt(0).Tag = Val(txtItem(2).Text)
        frmRptCust.optRpt(1).Tag = Val(txtItem(3).Text)
        frmRptCust.optRpt(2).Tag = Val(txtItem(4).Text)
        frmRptCust.Show vbModal
    Case 2:   'close
        Unload Me
    
    End Select
    
End Sub

Private Sub Form_Load()
Dim i As Integer
Dim txtSQL$

    'init date
    txtItem(0).Text = Format(Now, gDateFmt)
    txtItem(1).Text = Format(Now, gDateFmt)
    
    'Load Company Box
    txtSQL = "SELECT company_code, company_name FROM company"
    Call LoadBox_wText(cmbComp, txtSQL, 0, vALL)
                
    cmbStatus.clear
    cmbStatus.AddItem vALL, 0
    cmbStatus.AddItem "On Request", 1
    cmbStatus.AddItem "Quotation", 2
    cmbStatus.AddItem "Operation", 3
    cmbStatus.AddItem "Cancelled", 4
    cmbStatus.ListIndex = 0
     
    'load report list
    lstRpt.AddItem "Reservations by Departure Date", 0
    lstRpt.AddItem "Reservations by Creation Date", 1
    lstRpt.ListIndex = 0
    
    cmbMin.clear
    cmbMin.AddItem "Total Price", 0
    cmbMin.AddItem "Total Commission", 1
    cmbMin.AddItem "Total Received", 2
    cmbMin.ListIndex = 0
    
End Sub
Private Sub lstRpt_Click()
Dim txtSQL$
     
     Select Case lstRpt.ListIndex
     Case 0:
        txtSQL = "SELECT id, description FROM lookup WHERE type = 'MARKETING CODE' AND id > 0 ORDER BY description"
        Call LoadBox_wText(cmbMrkt, txtSQL, 0, vALL)
     
     End Select
     
     txtItem(1).enabled = True
     lbl(2).Caption = "&Date Range:"
    
End Sub

