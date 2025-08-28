VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmRPTTourPaxList 
   Caption         =   "Tour Passenger List"
   ClientHeight    =   5730
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6960
   LinkTopic       =   "Form1"
   ScaleHeight     =   5730
   ScaleWidth      =   6960
   StartUpPosition =   3  'Windows Default
   Begin Odyssey.ctlGetOfficeDept ctlSelectOD 
      Height          =   3705
      Left            =   150
      TabIndex        =   9
      Top             =   1470
      Width           =   6615
      _ExtentX        =   11668
      _ExtentY        =   6535
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Cancel"
      Height          =   375
      Index           =   1
      Left            =   5550
      TabIndex        =   5
      Top             =   5250
      Width           =   1215
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Print Report"
      Height          =   375
      Index           =   0
      Left            =   4170
      TabIndex        =   4
      Top             =   5250
      Width           =   1215
   End
   Begin VB.Frame fraTour 
      Caption         =   "Tour Series"
      Height          =   1335
      Left            =   150
      TabIndex        =   0
      Top             =   75
      Width           =   6615
      Begin VB.CheckBox chkPastDates 
         Caption         =   "Include Past Tour Series"
         Height          =   375
         Left            =   4320
         TabIndex        =   10
         Top             =   720
         Width           =   2055
      End
      Begin VB.ComboBox cmbTour 
         Height          =   315
         Left            =   3765
         TabIndex        =   3
         Text            =   "cmbTour"
         Top             =   315
         Width           =   2640
      End
      Begin MSComCtl2.DTPicker dtStartDate 
         Height          =   315
         Left            =   1290
         TabIndex        =   1
         Top             =   315
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         Format          =   49872897
         CurrentDate     =   37957
      End
      Begin MSComCtl2.DTPicker dtEndDate 
         Height          =   315
         Left            =   1290
         TabIndex        =   2
         Top             =   795
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         Format          =   49872897
         CurrentDate     =   37957
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Tour:"
         Height          =   225
         Index           =   2
         Left            =   2805
         TabIndex        =   8
         Top             =   360
         Width           =   765
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "End Date:"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   7
         Top             =   840
         Width           =   825
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Start Date:"
         Height          =   255
         Index           =   0
         Left            =   165
         TabIndex        =   6
         Top             =   360
         Width           =   900
      End
   End
End
Attribute VB_Name = "frmRPTTourPaxList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' dc-mod #1541 2013-08-15 Tour Series reports, default to current season

Option Explicit

' dc-mod #1541
Dim sKeyword As String
Private Sub chkPastDates_Click()
    If Len(sKeyword) > 0 Then
        cmbTour.Text = sKeyword
    End If
    cmbTour_LostFocus
End Sub
' end

Private Sub cmdMain_Click(Index As Integer)
    Select Case Index
    Case 0: 'Run Report
        Dim param()                 As String
        Dim sort()                  As String
        Dim subfrmTxt()             As String
        Dim frmTxt                  As String
        Dim frmGrpTxt               As String
        Dim rptTitle                As String
        Dim rptName                 As String

        If cmbTour.listIndex < 0 Then
            MsgBox "Please select a tour series.", vbInformation, GetAppTitle
            Exit Sub
        End If
        
        rptTitle = Me.Caption
        rptName = gRPTDIR & "TourPaxList.rpt"

        On Error GoTo Error_Handler

        ReDim param(4)
        param(1) = 0    '0 = Don't Display Notes, 1 = Display Notes
        param(2) = CStr(cmbTour.ItemData(cmbTour.listIndex))
        param(3) = CStr(Format(dtStartDate.Value, "dd mmm yy"))
        param(4) = CStr(Format(dtEndDate.Value, "dd mmm yy"))
        ReDim sort(0)
        ReDim subfrmTxt(0)
        frmGrpTxt = ""

        frmTxt = ""
        If ctlSelectOD.GetOfficeCount <> ctlSelectOD.GetSelectedOfficeCount Then
            frmTxt = frmTxt & " AND {usp_passenger_list_rep;1.office_id} in [" & _
                Replace(ctlSelectOD.GetSelectedOfficesKey, vbTab, ",") & "]"
        End If
        If ctlSelectOD.GetDepartmentCount <> ctlSelectOD.GetSelectedDepartmentCount Then
            frmTxt = frmTxt & " AND {usp_passenger_list_rep;1.department_id} in [" & _
            Replace(ctlSelectOD.GetSelectedDepartmentsKey, vbTab, ",") & "]"
        End If
        If Len(frmTxt) > 0 Then
            frmTxt = Right(frmTxt, Len(frmTxt) - 5)
        End If

        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
        
    Case 1: 'Cancel
        Unload Me
    End Select
    
    Exit Sub
Error_Handler:
    Call Ehandler(Err.Number, Err.Description)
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

Private Sub dtStartDate_Change()
    dtEndDate.Value = dtStartDate.Value
End Sub

Private Sub Form_Load()

    dtStartDate.Value = Date
    dtEndDate.Value = Date
    
    cmbTour.clear
    ctlSelectOD.ConnectionString = gDB.ConnectionString
End Sub

Private Sub Form_Resize()
    On Error Resume Next

    cmdMain(1).Top = Me.height - 885
    cmdMain(1).Left = Me.width - 1530
    cmdMain(0).Top = Me.height - 885
    cmdMain(0).Left = Me.width - 2910
    
    fraTour.width = Me.width - 465
    ctlSelectOD.width = Me.width - 465
    ctlSelectOD.height = Me.height - 2430
End Sub

Private Sub cmbTour_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Or KeyAscii = vbKeyTab Then
        Call cmbTour_LostFocus
    End If
End Sub

Private Sub cmbTour_LostFocus()
Dim txtSQL$
    
    If cmbTour.listIndex >= 0 Then Exit Sub
    If Len(Trim(cmbTour.Text)) <= 0 Then Exit Sub
    
    If IsNumeric(cmbTour.Text) = True Then
        txtSQL = "SELECT DISTINCT tour_id, tour.description + '(' + vwLK_SEASON.description + ')' AS description FROM dbo.tour (nolock) INNER JOIN vwLK_SEASON ON tour.season = vwLK_SEASON.id WHERE tour_id = " & Val(cmbTour.Text) & " AND group_id <> 0 ORDER BY description"
    Else
        ' dc-mod #1541
        sKeyword = cmbTour.Text
        ' end
        If chkPastDates.Value = vbChecked Then
            txtSQL = "SELECT DISTINCT tour_id, tour.description + '(' + vwLK_SEASON.description + ')' AS description FROM dbo.tour (nolock) INNER JOIN vwLK_SEASON ON tour.season = vwLK_SEASON.id WHERE tour.description like '" & Trim(FixQuote(cmbTour.Text)) & "%' AND group_id <> 0 ORDER BY description, tour_id"
        Else
            txtSQL = "SELECT DISTINCT tour_id, max(tour.description + '(' + vwLK_SEASON.description + ')') AS description FROM dbo.tour (nolock) INNER JOIN vwLK_SEASON ON tour.season = vwLK_SEASON.id WHERE tour.description like '" & Trim(FixQuote(cmbTour.Text)) & "%' AND group_id <> 0 GROUP BY tour_id HAVING MAX(tour_date) >= DateAdd(m, -6, getdate()) ORDER BY description, tour_id"
        End If
    End If
    cmbTour.clear
    If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
        Do Until RECSET(0).EOF
            cmbTour.AddItem RECSET(0)("tour_id") & " - " & RECSET(0)("description")
            cmbTour.ItemData(cmbTour.NewIndex) = RECSET(0)("tour_id")
        RECSET(0).MoveNext
        Loop
        ' dc-mod #1541
        ChooseText_wTourId cmbTour, cmbTour.Text
        ' end
    End If

End Sub

Private Sub cmbTour_DropDown()
    Call cmbTour_LostFocus
End Sub
