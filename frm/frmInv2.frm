VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmInv2 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Release Allotments / Inventory"
   ClientHeight    =   2370
   ClientLeft      =   2985
   ClientTop       =   1095
   ClientWidth     =   5010
   ForeColor       =   &H80000008&
   Icon            =   "frmInv2.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2370
   ScaleWidth      =   5010
   ShowInTaskbar   =   0   'False
   Begin VB.ComboBox cmbDept 
      Height          =   315
      Left            =   1800
      TabIndex        =   9
      Text            =   "cmbDept"
      Top             =   480
      Width           =   3135
   End
   Begin VB.ComboBox cmbOffice 
      Height          =   315
      Left            =   1800
      TabIndex        =   7
      Text            =   "cmbOffice"
      Top             =   120
      Width           =   3135
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   0
      ScaleHeight     =   615
      ScaleWidth      =   5010
      TabIndex        =   6
      Top             =   1755
      Width           =   5010
      Begin VB.CommandButton btnAdm 
         Caption         =   "&Print"
         Height          =   375
         Index           =   0
         Left            =   2280
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   120
         Width           =   1215
      End
      Begin VB.CommandButton btnAdm 
         Caption         =   "&Cancel"
         Height          =   375
         Index           =   2
         Left            =   3720
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   120
         Width           =   1215
      End
   End
   Begin MSComCtl2.DTPicker DTPick 
      Height          =   315
      Index           =   0
      Left            =   1800
      TabIndex        =   1
      Top             =   1320
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   556
      _Version        =   393216
      CustomFormat    =   "dd MMM yyyy"
      Format          =   54263811
      CurrentDate     =   36815
   End
   Begin MSComCtl2.DTPicker DTPick 
      Height          =   315
      Index           =   1
      Left            =   3600
      TabIndex        =   3
      Top             =   1320
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   556
      _Version        =   393216
      CustomFormat    =   "dd MMM yyyyy"
      Format          =   54263811
      CurrentDate     =   36815
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      Caption         =   "Department:"
      Height          =   255
      Left            =   240
      TabIndex        =   10
      Top             =   510
      Width           =   1335
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Office:"
      Height          =   255
      Left            =   240
      TabIndex        =   8
      Top             =   150
      Width           =   1335
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      Caption         =   "Release Date From:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   3
      Left            =   120
      TabIndex        =   0
      Tag             =   "1"
      Top             =   1350
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      Caption         =   "&to"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   10
      Left            =   3240
      TabIndex        =   2
      Tag             =   "1"
      Top             =   1350
      Width           =   255
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Print Release Report"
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
Attribute VB_Name = "frmInv2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Loading     As Boolean

Private Sub btnAdm_Click(Index As Integer)
    Call flemnu_Click(Index)
End Sub

Private Sub cmbOffice_Click()
    Dim txtSQL$
    
    cmbDept.clear
    txtSQL$ = "SELECT department_id, department FROM department where office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & "ORDER BY department"
    Call LoadBox_wText(cmbDept, txtSQL$, 0, "[None]")
    txtSQL$ = "SELECT  department_id FROM users where usr_id = '" & FixQuote(gUSRID) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then   'Office must have been retrieved from file
        Call ChooseItem(cmbDept, RECSET(0)("department_id"))
    Else
        Call ChooseItem(cmbDept, 0)
    End If
    
End Sub

Private Sub dtPick_LostFocus(Index As Integer)
    If CDate(DTPick(1).Value) < CDate(DTPick(0).Value) Then
        DTPick(1).Value = Format(DTPick(0).Value, gDateFmt)
    End If
End Sub

Private Sub flemnu_Click(Index As Integer)
    Dim i As Integer
    Dim j As Integer
    Dim k As Integer
    Dim newAllot As Integer
    Dim txtSQL$
    Dim stDate As String
    Dim EDate As String
    Dim frmTxt$
    Dim frmGrpTxt$
    Dim sort() As String
    Dim subfrmTxt() As String
    Dim param() As String
    Dim rptTitle As String
    Dim rptName As String
    Dim pOffice As String
    Dim pDept As String
    Dim AllotID As String
    
    frmTxt$ = ""
    frmGrpTxt = ""
    pOffice = cmbOffice.ItemData(cmbOffice.ListIndex)
    pDept = cmbDept.ItemData(cmbDept.ListIndex)
    ReDim sort(0)
    ReDim subfrmTxt(0)

    Select Case Index
    Case 0:  'run report
        If Not IsDate(DTPick(0).Value) Or Not IsDate(DTPick(1).Value) Then
            Call MsgBox("Enter valid DATES before Continuing.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        frmTxt$ = ""
        'convert date formats to crystal rpts date format
        stDate = "Date(" & Year(DTPick(0).Value) & ", " & Month(DTPick(0).Value) & ", " & day(DTPick(0).Value) & ")"
        EDate = "Date(" & Year(DTPick(1).Value) & ", " & Month(DTPick(1).Value) & ", " & day(DTPick(1).Value) & ")"
        
        ReDim param(4)
        param(1) = CStr(Format(DTPick(0).Value, gDateFmt))
        param(2) = CStr(Format(DTPick(1).Value, gDateFmt))
        param(3) = CDbl(pOffice)
        param(4) = CDbl(pDept)
        rptTitle = "Final Release Unsold Report"
        rptName = gRPTDIR & "final_release_unsold.rpt"

        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    
    Case 2:   'cancel
        Unload Me
    End Select
    
    Exit Sub
    
End Sub

Private Sub Form_Load()
Dim i As Integer
Dim txtSQL$

    Loading = True
    
    DTPick(0).Value = Now
    DTPick(1).Value = Now
        
    'load offices box
    txtSQL$ = "SELECT office_id, office_name FROM office ORDER BY office_name"
    Call LoadBox_wText(cmbOffice, txtSQL$, 0, "[None]")
    txtSQL$ = "SELECT office_id FROM users where usr_id = '" & FixQuote(gUSRID) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        Call ChooseItem(cmbOffice, RECSET(0)("office_id"))
    Else
        Call ChooseItem(cmbOffice, 0)
    End If
    
    'load departments box
    cmbDept.clear
    txtSQL$ = "SELECT department_id, department FROM department where office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & "ORDER BY department"
    Call LoadBox_wText(cmbDept, txtSQL$, 0, "[None]")
    txtSQL$ = "SELECT  department_id FROM users where usr_id = '" & FixQuote(gUSRID) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then   'Office must have been retrieved from file
        Call ChooseItem(cmbDept, RECSET(0)("department_id"))
    Else
        Call ChooseItem(cmbDept, 0)
    End If

End Sub

