VERSION 5.00
Begin VB.Form frmPckgsUpdate 
   Caption         =   "Mass Update of Packages"
   ClientHeight    =   9105
   ClientLeft      =   2430
   ClientTop       =   1110
   ClientWidth     =   11775
   LinkTopic       =   "Form1"
   ScaleHeight     =   9105
   ScaleWidth      =   11775
   Begin VB.TextBox txtModType 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   8160
      TabIndex        =   10
      Top             =   360
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.CheckBox chkSort 
      Caption         =   "Sort By Room/Meal Basis"
      Height          =   255
      Left            =   4560
      TabIndex        =   1
      Top             =   480
      Value           =   1  'Checked
      Width           =   2295
   End
   Begin VB.OptionButton optSelect 
      Caption         =   "Unselect All"
      Height          =   255
      Index           =   1
      Left            =   1800
      TabIndex        =   9
      Top             =   1920
      Width           =   1215
   End
   Begin VB.OptionButton optSelect 
      Caption         =   "Select All"
      Height          =   255
      Index           =   0
      Left            =   360
      TabIndex        =   8
      Top             =   1920
      Value           =   -1  'True
      Width           =   1215
   End
   Begin VB.CommandButton cmdReport 
      Caption         =   "Report"
      Height          =   375
      Left            =   10080
      TabIndex        =   3
      Top             =   5160
      Width           =   1575
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "Exit"
      Default         =   -1  'True
      Height          =   375
      Left            =   10080
      TabIndex        =   5
      Top             =   8520
      Width           =   1575
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "Update Packages"
      Height          =   375
      Left            =   10080
      TabIndex        =   4
      Top             =   6840
      Width           =   1575
   End
   Begin VB.ListBox lstPckg 
      Height          =   6585
      Left            =   360
      Style           =   1  'Checkbox
      TabIndex        =   2
      Top             =   2280
      Width           =   9495
   End
   Begin VB.ListBox lstTour 
      Height          =   840
      Left            =   360
      TabIndex        =   0
      Top             =   480
      Width           =   4095
   End
   Begin VB.Label Label2 
      Caption         =   "Select a Tour Variation(s) :"
      Height          =   255
      Left            =   360
      TabIndex        =   7
      Top             =   1560
      Width           =   2055
   End
   Begin VB.Label Label1 
      Caption         =   "Select a Tour Series :"
      Height          =   255
      Left            =   360
      TabIndex        =   6
      Top             =   120
      Width           =   1695
   End
End
Attribute VB_Name = "frmPckgsUpdate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim sLoading As Boolean
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long


Private Sub cmdExit_Click()
    Unload Me
End Sub

Private Sub cmdReport_Click()
    
Dim i   As Integer
Dim frmTxt As String
Dim frmGrpTxt As String
Dim sort() As String
Dim param() As String
Dim subfrmTxt() As String
Dim rptTitle As String
Dim rptName As String
        
    'Validate selection list
    If lstTour.selCount <= 0 Then
        Call MsgBox("Select a tour series.", vbExclamation, GetAppTitle)
        Exit Sub
    End If
    
    'Validate selection list
    If lstTour.selCount > 0 And lstPckg.selCount <= 0 Then
        Call MsgBox("Select a package(s).", vbExclamation, GetAppTitle)
        Exit Sub
    End If
    
    packages = ""
    For i = 0 To lstPckg.ListCount - 1
        If lstPckg.Selected(i) = True Then
            If packages = "" Then
                packages = CStr(lstPckg.ItemData(i))
            Else
                packages = packages & "," & CStr(lstPckg.ItemData(i))
            End If
        End If
    Next i
            
    If txtModType.Text = "Package Layout" Then
        ReDim sort(0)
        ReDim subfrmTxt(0)
        frmTxt = ""
        frmGrpTxt = ""
        ReDim param(7)
        param(1) = "2"
        param(2) = "1"
        param(3) = CStr(lstTour.ItemData(lstTour.ListIndex))
        param(4) = CStr(Me.Tag)
        param(5) = CStr(packages)
        param(6) = CStr(FixQuote(gUSRID))
        param(7) = CStr(iNewPackageUpgradeGroup)
        
        rptTitle = "Tour/Variation Mass Update"
        rptName = gRPTDIR & "TourSeriesUpdate.rpt"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    ElseIf txtModType.Text = "Pax Itinerary" Then
        ReDim sort(0)
        ReDim subfrmTxt(0)
        frmTxt = ""
        frmGrpTxt = ""
        ReDim param(7)
        param(1) = "2"
        param(2) = "2"
        param(3) = CStr(lstTour.ItemData(lstTour.ListIndex))
        param(4) = CStr(Me.Tag)
        param(5) = CStr(packages)
        param(6) = CStr(FixQuote(gUSRID))
        param(7) = CStr(iNewPackageUpgradeGroup)
        
        rptTitle = "Tour/Variation Mass Update"
        rptName = gRPTDIR & "PckgPaxItinUpdate.rpt"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    ElseIf txtModType.Text = "Manage Change Itinerary" Then
        ReDim sort(0)
        ReDim subfrmTxt(0)
        frmTxt = ""
        frmGrpTxt = ""
        ReDim param(7)
        param(1) = "2"
        param(2) = "3"
        param(3) = CStr(lstTour.ItemData(lstTour.ListIndex))
        param(4) = CStr(Me.Tag)
        param(5) = CStr(packages)
        param(6) = CStr(FixQuote(gUSRID))
        param(7) = CStr(iNewPackageUpgradeGroup)
        
        rptTitle = "Tour/Variation Mass Update"
        rptName = gRPTDIR & "PckgDetItinUpdate.rpt"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    End If
    'optSelect(0).Value = True
    
End Sub

Private Sub cmdSave_Click()
Dim packages As String
Dim i As Integer
Dim txtSQL As String
Dim updateType As Integer

    'Validate selection list
    If lstTour.selCount <= 0 Then
        Call MsgBox("Select a tour series.", vbExclamation, GetAppTitle)
        Exit Sub
    End If
    
    'Validate selection list
    If lstTour.selCount > 0 And lstPckg.selCount <= 0 Then
        Call MsgBox("Select a package(s).", vbExclamation, GetAppTitle)
        Exit Sub
    End If
    
    packages = ""
    For i = 0 To lstPckg.ListCount - 1
        If lstPckg.Selected(i) = True Then
            If packages = "" Then
                packages = CStr(lstPckg.ItemData(i))
            Else
                packages = packages & "," & CStr(lstPckg.ItemData(i))
            End If
        End If
    Next i
    
    updateType = 0
    If txtModType.Text = "Package Layout" Then
        updateType = 1
    ElseIf txtModType.Text = "Pax Itinerary" Then
        updateType = 2
    ElseIf txtModType.Text = "Manage Change Itinerary" Then
        updateType = 3
    End If
    txtSQL = "exec dbo.usp_packages_mass_update 1, " & updateType & ", " & lstTour.ItemData(lstTour.ListIndex) & ", " & Me.Tag & ", '" & packages & "', '" & FixQuote(gUSRID) & "', " & iNewPackageUpgradeGroup
    If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
        If CInt(RECSET(0)("return_status")) = 0 Then
            Call MsgBox("Variation(s) have been successfully updated.", vbOKOnly, GetAppTitle)
            Exit Sub
        Else
            Call MsgBox("Update FAILED. Please try again.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
    Else
        Call MsgBox("Update FAILED. Please try again.", vbOKOnly, GetAppTitle)
        Exit Sub
    End If
End Sub

Private Sub Form_Activate()
Dim txtSQL As String

    If sLoading = True Then
        sLoading = False
        lstTour.clear
        lstPckg.clear
        
        txtSQL = "SELECT DISTINCT tour_id, CONVERT(varchar(5), tour_id) + ' - ' + description FROM dbo.tour WHERE package_id = " & Me.Tag & " ORDER BY tour_id"
        Call LoadBox(lstTour, txtSQL, 0)
    End If
End Sub

Private Sub Form_Load()
    
    Call InitForm(Me)
    sLoading = True
    
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
Dim rcds&

    If txtModType.Text = "Package Layout" Then
        'Delete any previous packages changes relating to this package
        txtSQL$ = "DELETE FROM dbo.package_detail_supplier_change WHERE package_id = " & Me.Tag & " AND usr_id = '" & FixQuote(gUSRID) & "'"
    ElseIf txtModType.Text = "Pax Itinerary" Then
        'Delete any previous pax itinerary changes relating to this package
        txtSQL$ = "DELETE FROM dbo.package_pax_itin_changes WHERE package_id = " & Me.Tag & " AND usr_id = '" & FixQuote(gUSRID) & "'"
    ElseIf txtModType.Text = "Manage Change Itinerary" Then
        'Delete any previous itinerary changes relating to this package
        txtSQL$ = "DELETE FROM dbo.package_detail_itin_changes WHERE package_id = " & Me.Tag & " AND usr_id = '" & FixQuote(gUSRID) & "'"
    End If
    rcds& = ATTEMPT(0, TRANSACTION, txtSQL$, True)

End Sub

Private Sub Form_Resize()

   Call ResizeMe(Me)
   
End Sub

Private Sub lstTour_Click()
Dim txtSQL As String

    If chkSort.Value = vbChecked Then
        'Sort by the value in the last set of brackets in the package description
        txtSQL = "SELECT package_id, '(' + convert(varchar(10), package_id) + ') ' + pckg_description + ' - ' + status as pckg_description " & _
                " FROM    ( " & _
                            " SELECT DISTINCT tour.package_id " & _
                                        ", dbo.RAT('(', ph.pckg_description, 1) as start_pos " & _
                                        ", dbo.RAT(')', ph.pckg_description, 1) as end_pos " & _
                                        ", ph.pckg_description " & _
                                        ", ph.status " & _
                            " FROM dbo.tour " & _
                            " INNER JOIN dbo.package_header_view as ph on tour.package_id = ph.package_id " & _
                            " WHERE tour.tour_id = " & lstTour.ItemData(lstTour.ListIndex) & _
                            " AND tour.package_id > 0 " & _
                            " AND tour.package_id <> " & Me.Tag & _
                            ") as tmp01 " & _
                " ORDER BY substring(pckg_description, start_pos, end_pos), pckg_description"
    Else
        'Sort by package description
        txtSQL = "SELECT DISTINCT tour.package_id, '(' + convert(varchar(10), tour.package_id) + ') ' + ph.pckg_description + ' - ' + ph.status as pckg_description " & _
        " FROM dbo.tour " & _
        " INNER JOIN dbo.package_header_view as ph ON tour.package_id = ph.package_id " & _
        " WHERE tour.tour_id = " & lstTour.ItemData(lstTour.ListIndex) & _
        " AND tour.package_id > 0 " & _
        " AND tour.package_id <> " & Me.Tag & _
        " ORDER by pckg_description"
    End If
    Call LoadBox(lstPckg, txtSQL, 0)

    optSelect(0).Value = True
    'Select ALL packages by default
    For i = 0 To lstPckg.ListCount - 1
        lstPckg.Selected(i) = True
    Next
End Sub


Private Sub optSelect_Click(Index As Integer)
Dim i As Integer

    If optSelect(0).Value = True Then
        'Select ALL packages
        For i = 0 To lstPckg.ListCount - 1
            lstPckg.Selected(i) = True
        Next
    Else
        'UnSelect ALL packages
        For i = 0 To lstPckg.ListCount - 1
            lstPckg.Selected(i) = False
        Next
    End If
End Sub
