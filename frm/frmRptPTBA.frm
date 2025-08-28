VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmRptPTBA 
   Caption         =   "Packages to be Advised"
   ClientHeight    =   5115
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7005
   LinkTopic       =   "Form1"
   ScaleHeight     =   5115
   ScaleWidth      =   7005
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame frameTabs 
      Caption         =   "office"
      Height          =   2895
      Index           =   1
      Left            =   3240
      TabIndex        =   10
      Top             =   1080
      Width           =   3135
      Begin Odyssey.ctlGetOfficeDept ctlGetOfficeDept1 
         Height          =   1935
         Left            =   480
         TabIndex        =   12
         Top             =   600
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   3413
      End
   End
   Begin VB.Frame frameTabs 
      Caption         =   "Product"
      Height          =   2655
      Index           =   0
      Left            =   120
      TabIndex        =   9
      Top             =   1080
      Width           =   3735
      Begin Odyssey.ctlGetProdSelections ctlGetProdSelections1 
         Height          =   1815
         Left            =   360
         TabIndex        =   11
         Top             =   480
         Width           =   2775
         _ExtentX        =   4895
         _ExtentY        =   3201
      End
   End
   Begin MSComctlLib.TabStrip TabStrip1 
      Height          =   3495
      Left            =   0
      TabIndex        =   8
      Top             =   720
      Width           =   6855
      _ExtentX        =   12091
      _ExtentY        =   6165
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   1
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin VB.PictureBox pBox2 
      Align           =   2  'Align Bottom
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   615
      Left            =   0
      ScaleHeight     =   615
      ScaleWidth      =   7005
      TabIndex        =   5
      Top             =   4500
      Width           =   7005
      Begin VB.CommandButton cmdCancel 
         Caption         =   "Cancel"
         Height          =   375
         Left            =   120
         TabIndex        =   7
         Top             =   120
         Width           =   1215
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "Print Report"
         Height          =   375
         Left            =   4080
         TabIndex        =   6
         Top             =   120
         Width           =   1215
      End
   End
   Begin VB.PictureBox pBox1 
      Align           =   1  'Align Top
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   615
      Left            =   0
      ScaleHeight     =   615
      ScaleWidth      =   7005
      TabIndex        =   0
      Top             =   0
      Width           =   7005
      Begin MSComCtl2.DTPicker dtST 
         Height          =   315
         Left            =   2160
         TabIndex        =   1
         Top             =   120
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         Format          =   65732609
         CurrentDate     =   37957
      End
      Begin MSComCtl2.DTPicker dtEN 
         Height          =   315
         Left            =   4920
         TabIndex        =   2
         Top             =   120
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         Format          =   65732609
         CurrentDate     =   37957
      End
      Begin VB.Label Label1 
         Caption         =   "Package Start Date"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   4
         Top             =   120
         Width           =   1695
      End
      Begin VB.Label Label1 
         Caption         =   "End Date"
         Height          =   255
         Index           =   1
         Left            =   3840
         TabIndex        =   3
         Top             =   120
         Width           =   855
      End
   End
End
Attribute VB_Name = "frmRptPTBA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCancel_Click()
    Unload Me
End Sub
Private Sub cmdPrint_Click()
    RunRpt
End Sub
Private Sub Form_Load()
    Dim i   As Integer
    With Me.TabStrip1
        .tabs.clear
        .tabs.Add 1, "BRAND", "Product"
        .tabs.Add 2, "OFFICE", "Office/Department"
    End With
    Me.dtST.Value = Date
    Me.dtEN.Value = Date
    Me.ctlGetOfficeDept1.ConnectionString = gDB.ConnectionString
    Me.ctlGetProdSelections1.HideTourCodes = True
    Me.ctlGetProdSelections1.ConnectionString = gDB.ConnectionString
    For i = Me.frameTabs.LBound To Me.frameTabs.UBound
        Me.frameTabs(i).Caption = ""
        Me.frameTabs(i).BorderStyle = vb6BorderStyleNone
    Next i
    SetVisFrame "BRAND"
End Sub
Private Sub Form_Resize()
    Dim i   As Integer
    On Error Resume Next
    With Me.TabStrip1
        .width = Me.ScaleWidth
        .height = Me.ScaleHeight - _
            (Me.pbox1.height + Me.pBox2.height + 150)
        For i = Me.frameTabs.LBound To Me.frameTabs.UBound
            Me.frameTabs(i).Left = .ClientLeft
            Me.frameTabs(i).Top = .ClientTop
            Me.frameTabs(i).width = .ClientWidth
            Me.frameTabs(i).height = .ClientHeight
        Next i
    End With
    With Me.ctlGetProdSelections1
        .Top = 0
        .height = Me.frameTabs(0).height - 50
        .width = Me.frameTabs(0).width - 50
        .Left = 0
        Me.ctlGetOfficeDept1.Left = .Left
        Me.ctlGetOfficeDept1.Top = .Top
        Me.ctlGetOfficeDept1.width = .width
        Me.ctlGetOfficeDept1.height = .height
    End With
End Sub
Private Sub TabStrip1_Click()
    SetVisFrame Me.TabStrip1.SelectedItem.Key
End Sub
Private Sub SetVisFrame(strKey As String)
    Dim i   As Integer
    For i = Me.frameTabs.LBound To Me.frameTabs.UBound
        Me.frameTabs(i).Visible = False
    Next i
    Select Case strKey
        Case "BRAND"
            Me.frameTabs(0).Visible = True
        Case "OFFICE"
            Me.frameTabs(1).Visible = True
    End Select
End Sub
Private Sub RunRpt()

    Dim param()                 As String
    Dim sort()                  As String
    Dim subfrmTxt()             As String
    Dim fc                      As Long
    Dim frmTxt                  As String
    Dim frmGrpTxt               As String
    Dim rptTitle                As String
    Dim rptName                 As String
    
    Dim brands                  As String
    Dim packageTypes            As String
    Dim tourMarkets             As String
    Dim tourClassifications     As String
    Dim pOffice                 As String
    Dim pDept                   As String
    
    Dim q                       As String
    
    On Error GoTo RR_ERR
    
    rptTitle = Me.Caption
    rptName = gRPTDIR & "PackageTBA.rpt"
    
    With Me.ctlGetProdSelections1
        brands = Replace(.GetSelectedBrandsKey, vbTab, ",")
        packageTypes = Replace(.GetSelectedPackageTypesKey, vbTab, ",")
        tourMarkets = Replace(.GetSelectedTourMarketsKey, vbTab, ",")
        tourClassifications = Replace(.GetSelectedTourClassesKey, vbTab, ",")
    End With
    With Me.ctlGetOfficeDept1
        pOffice = Replace(.GetSelectedOfficesKey, vbTab, ",")
        pDept = Replace(.GetSelectedDepartmentsKey, vbTab, ",")
    End With
    ReDim param(2)
    param(1) = CStr(Format(Me.dtST.Value, gDateFmt))
    param(2) = CStr(Format(Me.dtEN.Value, gDateFmt))
    ReDim sort(0)
    ReDim subfrmTxt(0)
    frmGrpTxt = ""
    
    fc = 0
    frmTxt = ""
    q = "pckg_tba_view"
    BuildSelFormula q, "brand_id", brands, fc, frmTxt
    BuildSelFormula q, "pckg_type", packageTypes, fc, frmTxt
    BuildSelFormula q, "tour_market_id", tourMarkets, fc, frmTxt
    BuildSelFormula q, "tour_classification_id", tourClassifications, fc, frmTxt
    BuildSelFormula q, "office_id", pOffice, fc, frmTxt
    BuildSelFormula q, "department_id", pDept, fc, frmTxt
    
    Call ViewReport(rptTitle, rptName, frmTxt, _
            param(), sort(), frmGrpTxt, subfrmTxt())

RR_END:
    On Error Resume Next
    Exit Sub
RR_ERR:
    Ehandler Err.Number, Err.Description
    GoTo RR_END
End Sub
Private Sub BuildSelFormula(report_qry As String, _
                            FldName As String, _
                            fldSelections As String, _
                            selCount As Long, _
                            SelFormula As String)
                            
    If fldSelections <> "" Then
        If selCount > 0 Then SelFormula = SelFormula & " AND "
        SelFormula = SelFormula & "{" & _
                    report_qry & "." & _
                    FldName & "} in [" & _
                    fldSelections & "]"
        selCount = selCount + 1
    End If

End Sub

