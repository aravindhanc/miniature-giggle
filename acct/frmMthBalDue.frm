VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmMthBalDue 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Monthly Balance Due Report"
   ClientHeight    =   3525
   ClientLeft      =   1950
   ClientTop       =   2130
   ClientWidth     =   7680
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3525
   ScaleWidth      =   7680
   Begin VB.Frame Frame1 
      Height          =   3015
      Left            =   360
      TabIndex        =   6
      Top             =   120
      Width           =   6615
      Begin VB.CheckBox chkIncludeDate 
         Caption         =   "Include?"
         Height          =   255
         Left            =   4560
         TabIndex        =   3
         Top             =   1560
         Width           =   1215
      End
      Begin VB.CommandButton cmdMain 
         Caption         =   "&Close"
         Height          =   375
         Index           =   1
         Left            =   4920
         TabIndex        =   5
         Top             =   2280
         Width           =   1215
      End
      Begin VB.CommandButton cmdMain 
         Caption         =   "&Run Report"
         Default         =   -1  'True
         Height          =   375
         Index           =   0
         Left            =   720
         TabIndex        =   4
         Top             =   2280
         Width           =   1215
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   300
         Index           =   0
         Left            =   2760
         TabIndex        =   0
         Top             =   337
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   529
         _Version        =   393216
         Format          =   69140481
         CurrentDate     =   36804
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   300
         Index           =   1
         Left            =   2760
         TabIndex        =   1
         Top             =   937
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   529
         _Version        =   393216
         Format          =   69140481
         CurrentDate     =   36804
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   300
         Index           =   2
         Left            =   2760
         TabIndex        =   2
         Top             =   1537
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   529
         _Version        =   393216
         Format          =   69140481
         CurrentDate     =   36804
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Transaction Date :"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   1
         Left            =   720
         TabIndex        =   9
         Top             =   1560
         Width           =   1575
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Reservations End Date :"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   0
         Left            =   360
         TabIndex        =   8
         Top             =   960
         Width           =   1935
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Reservations Start Date :"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   3
         Left            =   360
         TabIndex        =   7
         Top             =   360
         Width           =   1935
      End
   End
End
Attribute VB_Name = "frmMthBalDue"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub chkIncludeDate_Click()
    If chkIncludeDate.Value = 1 Then
        dtPick(2).enabled = True
    Else
        dtPick(2).enabled = False
    End If
End Sub

Private Sub cmdMain_Click(Index As Integer)
Dim frmTxt$
Dim frmGrpTxt$
Dim sort() As String
Dim param() As String
Dim subfrmTxt() As String
Dim rptTitle As String
Dim rptName As String
    
    If Index = 0 Then
        'Validate date ranges
        If CDate(dtPick(0).Value) > CDate(dtPick(1).Value) Then
            MsgBox "Please check the dates", vbOKOnly, GetAppTitle
            Exit Sub
        End If
        
        'Set Parameter List
        ReDim param(3)
        param(1) = Trim$(Format(dtPick(0).Value, gDateFmt))
        param(2) = Trim$(Format(dtPick(1).Value, gDateFmt))
        If chkIncludeDate.Value = 1 Then
            param(3) = Trim$(Format(dtPick(2).Value, gDateFmt))
        Else
            param(3) = ""
        End If
        ReDim sort(0)
        ReDim subfrmTxt(0)
        frmGrpTxt = ""
        rptTitle = "Monthly Balance Due Report"
        rptName = gRPTDIR & "acct_month_reports.rpt"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    Else
        Unload Me
    End If
End Sub

Private Sub Form_Load()
    
    dtPick(0).Format = dtpCustom
    dtPick(0).CustomFormat = gDateFmt
    dtPick(0).Value = Format(Now, gDateFmt)
    dtPick(1).Format = dtpCustom
    dtPick(1).CustomFormat = gDateFmt
    dtPick(1).Value = Now
    dtPick(2).Format = dtpCustom
    dtPick(2).CustomFormat = gDateFmt
    dtPick(2).Value = Now

    chkIncludeDate.Value = vbChecked
End Sub
