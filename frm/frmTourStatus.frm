VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmTourStatus 
   AutoRedraw      =   -1  'True
   Caption         =   "Status / Notes"
   ClientHeight    =   7680
   ClientLeft      =   255
   ClientTop       =   540
   ClientWidth     =   11550
   LinkTopic       =   "Form1"
   ScaleHeight     =   7680
   ScaleWidth      =   11550
   Begin VB.Frame frmNotes 
      Height          =   1020
      Left            =   4635
      TabIndex        =   18
      Top             =   6570
      Width           =   1320
      Begin VB.OptionButton optNotesAdd 
         Caption         =   "Add / Set"
         Height          =   255
         Left            =   120
         TabIndex        =   20
         Top             =   240
         Value           =   -1  'True
         Width           =   1005
      End
      Begin VB.OptionButton optNotesDelete 
         Caption         =   "Remove"
         Height          =   255
         Left            =   120
         TabIndex        =   19
         Top             =   600
         Width           =   1080
      End
   End
   Begin VB.ListBox lstNotes 
      Height          =   960
      Left            =   2280
      Style           =   1  'Checkbox
      TabIndex        =   17
      Top             =   6645
      Width           =   2295
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "Save"
      Height          =   375
      Left            =   10320
      TabIndex        =   16
      Top             =   6660
      Width           =   1095
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "Select"
      Height          =   375
      Left            =   960
      TabIndex        =   15
      Top             =   7200
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Height          =   615
      Left            =   240
      TabIndex        =   12
      Top             =   6480
      Width           =   1815
      Begin VB.OptionButton optNotes 
         Caption         =   "Notes"
         Height          =   255
         Left            =   960
         TabIndex        =   14
         Top             =   240
         Width           =   735
      End
      Begin VB.OptionButton optStatus 
         Caption         =   "Status"
         Height          =   255
         Left            =   120
         TabIndex        =   13
         Top             =   240
         Value           =   -1  'True
         Width           =   855
      End
   End
   Begin VB.CheckBox chkAllVariation 
      Caption         =   "Change all variations"
      Height          =   255
      Left            =   8415
      TabIndex        =   10
      Top             =   6660
      Width           =   1815
   End
   Begin VB.CheckBox chkPrecursor 
      Caption         =   "Show Precursors only"
      Height          =   255
      Left            =   240
      TabIndex        =   9
      Top             =   750
      Width           =   1935
   End
   Begin VB.ComboBox cmbStatus 
      Height          =   315
      ItemData        =   "frmTourStatus.frx":0000
      Left            =   240
      List            =   "frmTourStatus.frx":0002
      Style           =   2  'Dropdown List
      TabIndex        =   8
      Top             =   7080
      Width           =   735
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   10320
      TabIndex        =   7
      Top             =   7245
      Width           =   1095
   End
   Begin VB.ListBox lstDepDates 
      Height          =   2310
      Left            =   240
      Style           =   1  'Checkbox
      TabIndex        =   3
      Top             =   4200
      Width           =   1815
   End
   Begin VB.ListBox lstPckg 
      Height          =   1860
      ItemData        =   "frmTourStatus.frx":0004
      Left            =   240
      List            =   "frmTourStatus.frx":0006
      Style           =   1  'Checkbox
      TabIndex        =   2
      Top             =   1800
      Width           =   1815
   End
   Begin VB.ComboBox cmbTour 
      Height          =   315
      Left            =   225
      TabIndex        =   1
      Text            =   "cmbTour"
      Top             =   1125
      Width           =   1815
   End
   Begin VB.ComboBox cmbSeason 
      Height          =   315
      Left            =   240
      TabIndex        =   0
      Text            =   "cmbSeason"
      Top             =   360
      Width           =   1815
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid grdPackage 
      Height          =   5655
      Left            =   2280
      TabIndex        =   11
      Top             =   840
      Width           =   9135
      _ExtentX        =   16113
      _ExtentY        =   9975
      _Version        =   393216
      Cols            =   11
      AllowUserResizing=   1
      _NumberOfBands  =   1
      _Band(0).Cols   =   11
      _Band(0).GridLinesBand=   1
      _Band(0).TextStyleBand=   0
      _Band(0).TextStyleHeader=   0
   End
   Begin VB.Label Label4 
      Caption         =   "Departure Dates:"
      Height          =   255
      Left            =   240
      TabIndex        =   6
      Top             =   3960
      Width           =   1695
   End
   Begin VB.Label Label3 
      Caption         =   "Packages:"
      Height          =   255
      Left            =   240
      TabIndex        =   5
      Top             =   1560
      Width           =   1455
   End
   Begin VB.Label lblTitle 
      Height          =   495
      Left            =   2640
      TabIndex        =   4
      Top             =   360
      Width           =   6990
   End
End
Attribute VB_Name = "frmTourStatus"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' Form Description
' This form controls the updating of Tour Status and Tour Notation information
'
' Version
' v 2.0 - J.Pearson 17-Sep-02
' - Tour revised for combined status

Option Explicit
Dim clp$
Dim txtSQL$
Dim txtSQL2$
Dim txtSQL3$
Dim txtSQL4$
Dim txtSQL5$
Dim txtSQL6$
Dim txtSQL7$
Dim changeType$
Dim changeTest$
Dim srchStr1$
Dim srchStr2$
Dim srchStr3$
Dim srchStr4$
Dim mint_comb_desc
Dim mint_comb_status
Dim mint_comb_statusdesc
Dim mint_curr_status
Dim mint_group_id
Dim mint_group_desc
Dim mint_new_status
Dim mint_package_id
Dim mint_package_desc
Dim mint_tour_id
Dim mint_tour_date
Dim mint_pre_status_override
Dim mint_precursor
Dim rcds&
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean
Dim lstPckg_wide As Boolean
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long


Private Sub chkPrecursor_Click()

    If chkPrecursor.Value = vbChecked Then
        ' Precursors only
        chkAllVariation.Value = vbChecked
        txtSQL$ = "SELECT distinct tour_id, description FROM tour WHERE group_id <> 0 AND season = " & cmbSeason.ItemData(cmbSeason.ListIndex) & " AND precursor = 1 ORDER BY description"   'kc TP
    Else
        ' All tours
        chkAllVariation.Value = vbUnchecked
        txtSQL$ = "SELECT distinct tour_id, description FROM tour WHERE group_id <> 0 AND season = " & cmbSeason.ItemData(cmbSeason.ListIndex) & " ORDER BY description"   'kc TP
    End If

    Call LoadBox(cmbTour, txtSQL$, 0)
    clp$ = "Pckg" & vbTab & "Package Name" & vbTab & "Grp" & vbTab & "P'csr Date" & vbTab & "Curr Status" & vbTab & "New Status" & vbTab & ""
    Call CLEARHGrid(grdPackage, clp$)

End Sub

Private Sub cmbSeason_Click()

    If chkPrecursor.Value = vbChecked Then
        ' Precursors only
        txtSQL$ = "SELECT distinct tour_id, description FROM tour WHERE group_id <> 0 AND season = " & cmbSeason.ItemData(cmbSeason.ListIndex) & " AND precursor = 1 ORDER BY description"   'kc TP
    Else
        ' All tours
        txtSQL$ = "SELECT distinct tour_id, description FROM tour WHERE group_id <> 0 AND season = " & cmbSeason.ItemData(cmbSeason.ListIndex) & " ORDER BY description"   'kc TP
    End If

    Call LoadBox(cmbTour, txtSQL$, 0)
    
End Sub

Private Sub cmbStatus_Click()
Dim i As Integer
Dim j As Integer
    
    j = grdPackage.rowsel
    
    For i = grdPackage.row To grdPackage.rowsel
        If cmbStatus.ListIndex > -1 Then
            grdPackage.TextMatrix(i, mint_new_status) = cmbStatus.Text
            'KC Mod 2679, 12 May 2008
            'Allow updates on Combined Tours
            
'            If grdPackage.TextMatrix(i, mint_comb_status) <> "" Then
'                ' Disallow any changes relating to combined tours
'                    grdPackage.TextMatrix(i, grdPackage.col) = ""
'            End If
                
            If grdPackage.TextMatrix(i, mint_new_status) = _
                grdPackage.TextMatrix(i, mint_curr_status) Then
                ' Same status specified as existing status
                grdPackage.TextMatrix(i, grdPackage.col) = ""
            End If
        End If
    Next
    
' Flag any tour codes where the status has to change

    For i = 1 To grdPackage.Rows - 1
        grdPackage.row = i
        grdPackage.col = 0
        grdPackage.CellBackColor = &H8000000F
        
        If grdPackage.TextMatrix(i, mint_new_status) <> "" Then
                        grdPackage.CellBackColor = vbRed
        End If
    Next

' Reset counter ready for next status change
    grdPackage.row = j
    grdPackage.rowsel = j

End Sub

Private Sub cmbTour_Click()

    If chkPrecursor.Value = vbChecked Then
        ' Precursors only
        txtSQL$ = "SELECT distinct package_id, pckg_description FROM tour WHERE  tour_id = " & cmbTour.ItemData(cmbTour.ListIndex) & " AND group_id <> 0  AND precursor = 1"
    Else
        ' All tours
        txtSQL$ = "SELECT distinct package_id, pckg_description FROM tour WHERE  tour_id = " & cmbTour.ItemData(cmbTour.ListIndex) & " AND group_id <> 0"
    End If
    
    Call LoadBox_wText(lstPckg, txtSQL$, 0, "All")
    
    txtSQL$ = "SELECT distinct group_id, group_desc FROM tour WHERE tour_id = " & cmbTour.ItemData(cmbTour.ListIndex) & " AND group_id <> 0 ORDER BY group_id"
    Call LoadBox_wText(lstDepDates, txtSQL$, 0, "All")
    clp$ = "Pckg" & vbTab & "Package Name" & vbTab & "Grp" & vbTab & "P'csr Date" & vbTab & "Curr Status" & vbTab & "New Status" & vbTab & ""
    Call CLEARHGrid(grdPackage, clp$)

End Sub

Private Sub cmdCancel_Click()
Unload Me
End Sub

Private Sub cmdSave_Click()
Dim i As Integer
Dim j As Integer
Dim k As Integer
Dim pvTempVarA As String
Dim tour()
Dim note()
Dim reply&
Dim replyPre&

' Update databases

    gDB.BeginTrans
    changeTest$ = "No"

    If changeType$ = "Status" Then
        ' Update Status
        srchStr4$ = ""
        txtSQL$ = ""
            ' Update status on tour table
                
        txtSQL2$ = "UPDATE dbo.package_price " & _
            "SET dbo.package_price.sale_status = dbo.Tour.sale_status " & _
            "FROM  dbo.package_price INNER JOIN " & _
            "dbo.tour ON dbo.package_price.package_id = dbo.tour.package_id AND dbo.package_price.start_date = dbo.tour.tour_date "
            ' Update status on package price table
        
        txtSQL4$ = "UPDATE dbo.vw_statuscomb " & _
            "SET dbo.vw_statuscomb.sale_status = dbo.vw_statuscomb.sale_status_max " & _
            "WHERE (dbo.vw_statuscomb.package_id = 9878987) "
            ' Combined status on tour table
        txtSQL6$ = "UPDATE dbo.vw_statuscomb_package_price " & _
            "SET dbo.vw_statuscomb_package_price.sale_status = dbo.vw_statuscomb_package_price.sale_status " & _
            "WHERE (dbo.vw_statuscomb_package_price.package_id = 9878987) "
            ' Combined status on package_price table
        
' Build quieries to update tables with status changes

        For i = 1 To grdPackage.Rows - 1
            If grdPackage.TextMatrix(i, mint_new_status) <> "" And _
                grdPackage.TextMatrix(i, mint_curr_status) <> grdPackage.TextMatrix(i, mint_new_status) Then
                
                For j = 1 To cmbStatus.ListCount
                    ' Build queries to adjust tour
                    If grdPackage.TextMatrix(i, mint_new_status) = cmbStatus.List(j) Then
                        srchStr4$ = srchStr4$ & grdPackage.TextMatrix(i, mint_group_id) & "/.>"
                            ' Build string of group_id's to flag recs only where precursor tour change
                        changeTest$ = "Yes"
                            'changes need to be made to database
                                
                        If chkAllVariation.Value = vbChecked Then
                            ' All packages
                            txtSQL3$ = "UPDATE tour SET sale_status = " & cmbStatus.ItemData(j) & " " & _
                                "WHERE (group_id = " & grdPackage.TextMatrix(i, mint_group_id) & " AND tour_id = " & grdPackage.TextMatrix(i, mint_tour_id) & ");"
                            
                                If InStr(txtSQL$, txtSQL3$) = 0 Then
                                    txtSQL$ = txtSQL$ & txtSQL3$
                                End If
                        Else
                            ' Nominated packages only
                            txtSQL$ = txtSQL$ & "UPDATE tour SET sale_status = " & cmbStatus.ItemData(j) & " " & _
                                "WHERE (package_id = " & grdPackage.TextMatrix(i, mint_package_id) & " AND group_id = " & grdPackage.TextMatrix(i, mint_group_id) & " AND tour_id = " & grdPackage.TextMatrix(i, mint_tour_id) & ");"
                            'KC Mod 2679, 12 May 2008
                            'Check if combined tour modified
                            If grdPackage.TextMatrix(i, mint_precursor) = 0 And grdPackage.TextMatrix(i, mint_comb_status) <> "" And (grdPackage.TextMatrix(i, mint_new_status) <> grdPackage.TextMatrix(1, mint_curr_status)) Then
                                For k = 1 To grdPackage.Rows - 1
                                    If grdPackage.TextMatrix(k, mint_precursor) = 1 Then
                                        Exit For
                                    End If
                                Next k
                                If k < grdPackage.Rows Then
                                    If Len(grdPackage.TextMatrix(k, mint_new_status)) > 0 Then
                                        If grdPackage.TextMatrix(k, mint_new_status) = grdPackage.TextMatrix(i, mint_new_status) Then
                                            reply& = MsgBox("The satus of the combined tour " & grdPackage.TextMatrix(i, mint_package_desc) & " has changed to " & grdPackage.TextMatrix(i, mint_new_status), vbOKOnly, "Warning")
                                        Else
                                            reply& = MsgBox("You are attempting to change the satus of " & grdPackage.TextMatrix(i, mint_package_desc) & " to " & grdPackage.TextMatrix(i, mint_new_status) & "The precursor tour " & grdPackage.TextMatrix(k, mint_package_desc) & " has status:  " & grdPackage.TextMatrix(k, mint_new_status) & ".Do you wish to proceed?", vbYesNo, "Warning")
                                        End If
                                    Else
                                        reply& = MsgBox("You are attempting to change the satus of " & grdPackage.TextMatrix(i, mint_package_desc) & " to " & "a different status to the precursor tour " & grdPackage.TextMatrix(k, mint_package_desc) & ". Do you wish to proceed?", vbYesNo, "Warning")
                                    End If
                                Else
                                    reply& = MsgBox("You are attempting to change the satus of the precursor tour. Do you wish to proceed?", vbYesNo, "Warning")
                                End If
                            ElseIf grdPackage.TextMatrix(i, mint_precursor) = 0 And grdPackage.TextMatrix(i, mint_comb_status) <> "" And (grdPackage.TextMatrix(i, mint_new_status) <> grdPackage.TextMatrix(i, mint_comb_status)) Then
                                reply& = MsgBox("You are attempting to change the satus of " & grdPackage.TextMatrix(i, mint_package_desc) & " to " & "a different status to the precursor tour " & grdPackage.TextMatrix(i, mint_comb_desc) & " Do you wish to proceed?", vbYesNo, "Warning")
                            ElseIf grdPackage.TextMatrix(i, mint_precursor) = 1 Then
                                For k = 1 To grdPackage.Rows - 1
                                    If grdPackage.TextMatrix(k, mint_comb_status) <> "" Then
                                        If grdPackage.TextMatrix(k, mint_new_status) = "" Then
                                            replyPre& = MsgBox("You are attempting to change the satus of " & grdPackage.TextMatrix(i, mint_package_desc) & " to " & "a different status to the combined tour " & grdPackage.TextMatrix(k, mint_package_desc) & " Do you wish to override the status of the combined tour?", vbYesNo, "Warning")
                                        Else
                                            replyPre& = vbNo
                                        End If
                                        If replyPre& = vbNo Then
                                            grdPackage.TextMatrix(k, mint_pre_status_override) = 1
                                        Else
                                            grdPackage.TextMatrix(k, mint_pre_status_override) = 0
                                        End If
                                    End If
                                Next k
                            End If
                            If reply& = vbCancel Then
                                grdPackage.TextMatrix(i, mint_pre_status_override) = 1
                                grdPackage.TextMatrix(i, mint_new_status) = grdPackage.TextMatrix(i, mint_curr_status)
                            ElseIf reply& = vbYes Then
                                grdPackage.TextMatrix(i, mint_pre_status_override) = 1
                            Else
                                grdPackage.TextMatrix(i, mint_pre_status_override) = 0
                            End If
                        End If
                    End If
                Next
                
'                If InStr(txtSQL2$, "WHERE") = 0 Then
'                    txtSQL2$ = txtSQL2$ & " WHERE "
'                Else
'                    txtSQL2$ = txtSQL2$ & " OR "
'                End If
                
                If chkAllVariation.Value = vbChecked Then
                    ' Build queries to adjust package_price
                    ' All packages
                                       
                    txtSQL3$ = "((dbo.tour.group_id = " & grdPackage.TextMatrix(i, mint_group_id) & ") AND (tour_id = " & grdPackage.TextMatrix(i, mint_tour_id) & "))"
                            
                    If InStr(txtSQL2$, txtSQL3$) = 0 Then

                        If InStr(txtSQL2$, "WHERE") = 0 Then
                            txtSQL2$ = txtSQL2$ & " WHERE "
                        Else
                            txtSQL2$ = txtSQL2$ & " OR "
                        End If
                    
                        txtSQL2$ = txtSQL2$ & txtSQL3$
                    End If
                Else
                    If InStr(txtSQL2$, "WHERE") = 0 Then
                        txtSQL2$ = txtSQL2$ & " WHERE "
                    Else
                        txtSQL2$ = txtSQL2$ & " OR "
                    End If
                    ' Nominated packages only
                    txtSQL2$ = txtSQL2$ & "((dbo.package_price.package_id = " & grdPackage.TextMatrix(i, mint_package_id) & ") AND (dbo.tour.group_id = " & grdPackage.TextMatrix(i, mint_group_id) & "))"
                End If
                    
            End If
            
        Next
            
' END - Build quieries to update tables with status changes
            
' Run queries to update tables with status changes
            
        If changeTest$ = "Yes" Then
        ' 1
            ' records to change in database
            txtSQL$ = mId(txtSQL$, 1, Len(txtSQL$) - 1)
            
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) >= 0 Then
                ' Run query on tour table
                '2
                If ATTEMPT(0, TRANSACTION, txtSQL2$, False) < 0 Then
                    ' Run query on package_price table
                    '3
                    gDB.RollbackTrans
                    MsgBox "Changes not saved"
                    Screen.MousePointer = vbDefault
                    Exit Sub
                Else
                    ' Update screen status for combined tours
                    txtSQL$ = "SELECT * FROM vw_statuscomb_sub1 WHERE ((package_id = 987987))"
                        ' Get status for all combined tour codes showing on screen
                        For i = 1 To grdPackage.Rows - 1
                            'KC Mod 2679, 12 May 2008
                            'check if combined status override allowed for this tour and do not include in update.
                            If grdPackage.TextMatrix(i, mint_pre_status_override) = 0 Then
                                txtSQL3$ = " OR ((package_id = " & grdPackage.TextMatrix(i, mint_package_id) & ") AND (tour_date = '" & Format(grdPackage.TextMatrix(i, mint_tour_date), gDateFmt) & "'))"
                            End If
                                                
                            If InStr(txtSQL$, txtSQL3$) = 0 Then
                                '4
                                txtSQL$ = txtSQL$ & txtSQL3$
                            End If
                                '4
                        Next
                
                    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
            
                        If rcds& > 0 Then
                            '5
                            Do Until RECSET(0).EOF
                                'Update screen with max status for combined tours
                                For i = 1 To grdPackage.Rows - 1
                            
                                    If grdPackage.TextMatrix(i, mint_package_id) = RECSET(0)("package_id") And _
                                        grdPackage.TextMatrix(i, mint_tour_date) = Format(RECSET(0)("tour_date"), gDateFmt) And _
                                        grdPackage.TextMatrix(i, mint_tour_id) <> RECSET(0)("pcsr_tour_id") Then
                                            ' If combined tour
                                            '6
                                            If grdPackage.TextMatrix(i, mint_comb_status) = "" Or grdPackage.TextMatrix(i, mint_comb_status) < RECSET(0)("pcsr_sale_status") Then
                                                ' Update if status is more restrictive (On Apply vs Open)
                                                '7
                                                grdPackage.TextMatrix(i, mint_comb_desc) = Format(RECSET(0)("pcsr_tour_date"), "ddmmmyy") & " - " & RECSET(0)("pcsr_desc")
                                                grdPackage.TextMatrix(i, mint_comb_status) = RECSET(0)("pcsr_sale_status")
                                                grdPackage.TextMatrix(i, mint_comb_statusdesc) = RECSET(0)("pcsr_sale_status_desc")
                                            End If
                                                '7
                                    End If
                                        '6
                                Next
                                RECSET(0).MoveNext
                            Loop
                        End If
                            '5
                    txtSQL$ = "SELECT * FROM vw_statuscomb " & _
                                "WHERE group_id IN (" & srchStr2$ & ") AND tour_id = " & cmbTour.ItemData(cmbTour.ListIndex)
                                
                    For i = 1 To grdPackage.Rows - 1
                        If grdPackage.TextMatrix(i, mint_pre_status_override) = 1 Then
                            txtSQL$ = txtSQL$ & " AND NOT ((package_id = " & grdPackage.TextMatrix(i, mint_package_id) & ") AND (tour_date = '" & Format(grdPackage.TextMatrix(i, mint_tour_date), gDateFmt) & "'))"
                        End If
                    Next i
                                
                    ' Create query to update all combined tours with most restrictive status
                    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
                    txtSQL4$ = ""
                    txtSQL6$ = ""

                        If rcds& > 0 Then
                            '8
                            Do Until RECSET(0).EOF
                                
                    
                                txtSQL4$ = txtSQL4$ & "UPDATE dbo.tour " & _
                                    "SET dbo.tour.sale_status = " & RECSET(0)("sale_status_max") & " " & _
                                    "WHERE ((dbo.tour.package_id = '" & RECSET(0)("package_id") & "'" & _
                                    " AND dbo.tour.tour_date = '" & Format(RECSET(0)("tour_date"), gDateFmt) & "'));"
                                    ' Query to update tour
                                txtSQL6$ = txtSQL6$ & "UPDATE dbo.package_price " & _
                                    "SET dbo.package_price.sale_status = " & RECSET(0)("sale_status_max") & " " & _
                                    "WHERE ((dbo.package_price.package_id = '" & RECSET(0)("package_id") & "'" & _
                                    " AND dbo.package_price.start_date = '" & Format(RECSET(0)("tour_date"), gDateFmt) & "'));"
                                    ' Query to update package price
                                RECSET(0).MoveNext
                            Loop
                        End If
                            '8
                        
' END - Run queries to update tables with status changes
                        
' Update screen with revised status

                        If txtSQL4$ <> "" Then
                            'Run queries to update combined tours with most restrictive status
                        '9
                            If ATTEMPT(0, TRANSACTION, txtSQL4$, False) < 0 Then
                                '10
                                ' Update status in tour table
                                gDB.RollbackTrans
                                MsgBox "Changes not saved"
                                Screen.MousePointer = vbDefault
                                Exit Sub
                            Else
                                If ATTEMPT(0, TRANSACTION, txtSQL6$, False) < 0 Then
                                    '11
                                    'Update status in package_price table
                                    gDB.RollbackTrans
                                    MsgBox "Changes not saved"
                                    Screen.MousePointer = vbDefault
                                    Exit Sub
                                End If
                                    '11
                            End If
                            '10
                        End If
                            '9
                                
                    txtSQL$ = "SELECT 0, Package_ID, pckg_description, group_id, group_desc, tour_id, tour_date, sale_status_desc FROM tour_status_view WHERE package_id IN (" & srchStr1$ & ") AND group_id IN (" & srchStr2$ & ") AND tour_id = " & cmbTour.ItemData(cmbTour.ListIndex) & " ORDER BY group_id, pckg_description"
                        ' Create query to get revised status for all selected packages on screen
                    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
                                    
                        If rcds& > 0 Then
                            '12
                            Me.grdPackage.Redraw = False
'                            Me.AutoRedraw = False
                                Do Until RECSET(0).EOF
                                    For i = 1 To grdPackage.Rows - 1
                                        If grdPackage.TextMatrix(i, mint_package_id) = RECSET(0)("package_id") And _
                                            grdPackage.TextMatrix(i, mint_tour_id) = RECSET(0)("tour_id") And _
                                            grdPackage.TextMatrix(i, mint_group_id) = RECSET(0)("group_id") Then
                                                '13
                                            
                                            If grdPackage.TextMatrix(i, mint_curr_status) <> RECSET(0)("sale_status_desc") Then
                                                '14
                                                grdPackage.TextMatrix(i, mint_curr_status) = RECSET(0)("sale_status_desc")
                                                grdPackage.row = i
                                                grdPackage.col = 0
                                                grdPackage.CellBackColor = vbGreen
                                            End If
                                                '14
                                        End If
                                            '13
                                    Next
                                    RECSET(0).MoveNext
                                Loop
                            Me.grdPackage.Redraw = True
                            Me.grdPackage.Refresh

                        End If
                            '12

                        For i = 1 To grdPackage.Rows - 1
                            'Empty existing entries from change column
                            grdPackage.TextMatrix(i, mint_new_status) = ""
                        Next
                    End If
                        '3
' END - Update screen with revised status
                
                Else
                    gDB.RollbackTrans
                    MsgBox "Changes not saved"
                    Screen.MousePointer = vbDefault
                    Exit Sub
                End If
                 '2
            Else
                MsgBox "No records to change"
            End If
                '1
                
    ElseIf changeType$ = "Notes" Then
        ' Update Notes
        
        ' Determine what Packages have been selected
        srchStr1$ = ""
        
        For i = 1 To lstPckg.ListCount - 1
            If lstPckg.Selected(i) = True Or lstPckg.Selected(0) = True Then
                'if item selected or 'ALL' selected
                srchStr1$ = srchStr1$ & lstPckg.ItemData(i) & ", "
            End If
        Next i
        
        If Len(srchStr1$) < 1 Then
            'No packages specified to change
            gDB.CommitTrans
            MsgBox "No records to change"
            Exit Sub
        End If
        
        srchStr1$ = mId(srchStr1$, 1, Len(srchStr1$) - 2)
        
        
        ' Determine what departure dates have been selected
        
        srchStr2$ = ""
        
        For i = 1 To lstDepDates.ListCount - 1
            If lstDepDates.Selected(i) = True Or lstDepDates.Selected(0) = True Then
                'if item selected or 'ALL' selected
                srchStr2$ = srchStr2$ & lstDepDates.ItemData(i) & ", "
            End If
        Next i
        
        If Len(srchStr2$) < 1 Then
            'No dep dates specified to change
            gDB.CommitTrans
            MsgBox "No records to change"
            Exit Sub
        End If
        
        srchStr2$ = mId(srchStr2$, 1, Len(srchStr2$) - 2)
        
        ' Determine what Notes have been selected
        srchStr3$ = ""
        txtSQL$ = ""
        
        ' Determine what Notes have been selected
        
        For i = 1 To lstNotes.ListCount - 1
            If lstNotes.Selected(i) = True Or lstNotes.Selected(0) = True Then
                'if item selected or 'ALL' selected
                srchStr3$ = srchStr3$ & lstNotes.ItemData(i) & ", "
            End If
        Next i
        
        If Len(srchStr3$) < 1 Then
            'Nothing to change
            gDB.CommitTrans
            MsgBox "No records to change"
            Exit Sub
        End If
    
        srchStr3$ = mId(srchStr3$, 1, Len(srchStr3$) - 2)
    
        If optNotesDelete.Value = True Then
            ' Delete option selected
            txtSQL$ = ""
            
                If chkAllVariation.Value = vbChecked Then
                    ' All packages
                    
                    txtSQL3$ = "DELETE FROM tour_note WHERE group_id IN (" & srchStr2$ & ") AND tour_id IN (" & cmbTour.ItemData(cmbTour.ListIndex) & ") AND lookup_id IN (" & srchStr3$ & ")"
                    ' Delete existing data from table
                    
                    If InStr(txtSQL$, txtSQL3$) = 0 Then
                        txtSQL$ = txtSQL$ & txtSQL3$
                    End If
                Else
                    ''txtSQL$ = "DELETE FROM tour_note WHERE package_id IN (" & srchStr1$ & ") AND group_id IN (" & srchStr2$ & ") AND lookup_id IN (" & srchStr3$ & ")"
                    ' Delete existing data from table
                    txtSQL$ = "select package_id, tour_date from dbo.tour where package_id IN (" & srchStr1$ & ") AND group_id IN (" & srchStr2$ & ")"
                    rcds& = ATTEMPT(1, QUERY, txtSQL$, True)
                    If CInt(rcds&) > 0 Then
                        txtSQL$ = ""
                        Do Until RECSET(1).EOF
                        
                            If txtSQL$ = "" Then
                                txtSQL$ = "DELETE FROM tour_note WHERE package_id = " & RECSET(1)("package_id") & " AND tour_date = '" & Format(RECSET(1)("tour_date"), gDateFmt) & "' AND lookup_id IN (" & srchStr3$ & ")"
                            Else
                                txtSQL$ = txtSQL$ & ";DELETE FROM tour_note WHERE package_id = " & RECSET(1)("package_id") & " AND tour_date = '" & Format(RECSET(1)("tour_date"), gDateFmt) & "' AND lookup_id IN (" & srchStr3$ & ")"
                            End If
                           
                            RECSET(1).MoveNext
                        Loop
                    End If
                    
                End If
                
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) >= 0 Then
                    
                    Else
                        gDB.RollbackTrans
                        MsgBox "Changes not saved"
                        Screen.MousePointer = vbDefault
                        Exit Sub
                    End If
                
            ElseIf optNotesAdd.Value = True Then
                    ' Add option selected
                    txtSQL$ = ""
                    
                    If chkAllVariation.Value = vbChecked Then
                        
                        txtSQL3$ = "DELETE FROM tour_note WHERE group_id IN (" & srchStr2$ & ") AND tour_id IN (" & cmbTour.ItemData(cmbTour.ListIndex) & ") AND lookup_id IN (" & srchStr3$ & ")"
                        ' Delete existing data from table
                        
                        If InStr(txtSQL$, txtSQL3$) = 0 Then
                            txtSQL$ = txtSQL$ & txtSQL3$
                        End If
                        ' Delete existing data from table
                    Else
                        
                        txtSQL$ = "select package_id, tour_date from dbo.tour where package_id IN (" & srchStr1$ & ") AND group_id IN (" & srchStr2$ & ")"
                        rcds& = ATTEMPT(1, QUERY, txtSQL$, True)
                        If CInt(rcds&) > 0 Then
                            txtSQL$ = ""
                            Do Until RECSET(1).EOF
                            
                                If txtSQL$ = "" Then
                                    txtSQL$ = "DELETE FROM tour_note WHERE package_id = " & RECSET(1)("package_id") & " AND tour_date = '" & Format(RECSET(1)("tour_date"), gDateFmt) & "' AND lookup_id IN (" & srchStr3$ & ")"
                                Else
                                    txtSQL$ = txtSQL$ & ";DELETE FROM tour_note WHERE package_id = " & RECSET(1)("package_id") & " AND tour_date = '" & Format(RECSET(1)("tour_date"), gDateFmt) & "' AND lookup_id IN (" & srchStr3$ & ")"
                                End If
                               
                                RECSET(1).MoveNext
                            Loop
                        End If
                    End If
                    
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) >= 0 Then
                        txtSQL$ = ""
                        
                        If chkAllVariation.Value = vbChecked Then
                            ' All packages
                        
                            txtSQL3$ = "INSERT INTO tour_note SELECT tour_id, group_id, tour_date, package_id, lookup_type, lookup_id FROM tour_note_view2 WHERE group_id IN (" & srchStr2$ & ") AND tour_id IN (" & cmbTour.ItemData(cmbTour.ListIndex) & ") AND lookup_id IN (" & srchStr3$ & ")"
                            ' Delete existing data from table
                                
                            If InStr(txtSQL$, txtSQL3$) = 0 Then
                                txtSQL$ = txtSQL$ & txtSQL3$
                            End If
                        
                            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                                gDB.RollbackTrans
                                MsgBox "Changes not saved"
                                Screen.MousePointer = vbDefault
                                Exit Sub
                            End If
                                
                        Else
                        
                            txtSQL$ = "select package_id, tour_date from dbo.tour where package_id IN (" & srchStr1$ & ") AND group_id IN (" & srchStr2$ & ")"
                            rcds& = ATTEMPT(1, QUERY, txtSQL$, True)
                            If CInt(rcds&) > 0 Then
                                txtSQL$ = ""
                                Do Until RECSET(1).EOF
                                    txtSQL$ = "INSERT INTO tour_note SELECT tour_id, group_id, tour_date, package_id, lookup_type, lookup_id FROM tour_note_view2 WHERE package_id = " & RECSET(1)("package_id") & " AND tour_date = '" & Format(RECSET(1)("tour_date"), gDateFmt) & "' AND lookup_id IN (" & srchStr3$ & ")"
                                    If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                                        gDB.RollbackTrans
                                        MsgBox "Changes not saved"
                                        Screen.MousePointer = vbDefault
                                        Exit Sub
                                    End If
                                                                      
                                    RECSET(1).MoveNext
                                Loop
                            End If
                        End If
                    Else
                        gDB.RollbackTrans
                        MsgBox "Changes not saved"
                        Screen.MousePointer = vbDefault
                        Exit Sub
                    End If
            End If
        
        ' Refresh screen
        'KC Mod 2359, 24 May 2007
        'clear notes selection box
        For i = 1 To lstNotes.ListCount - 1
            lstNotes.Selected(i) = False
        Next i
        
        Call cmdSelect_Click
    
    End If

    gDB.CommitTrans

End Sub

Private Sub cmdSelect_Click()
'Fill package grid
Dim i As Integer
   
    If optStatus.Value = True Then
        changeType$ = "Status"
        lblTitle.Caption = "Tour Status : Change status in the New Status column and then 'Save' to update"
        lstNotes.Visible = False
        frmNotes.Visible = False
        clp$ = "Pckg" & vbTab & "Package Name" & vbTab & "Grp" & vbTab & "P'csr Date" & vbTab & "Curr Status" & vbTab & "New Status" & vbTab & ""
        Call CLEARHGrid(grdPackage, clp$)
    Else
        changeType$ = "Notes"
        lblTitle.Caption = "Tour Note : Change the value in the Note list box, select the update type and then 'Save' to update"
        lstNotes.Visible = True
        frmNotes.Visible = True
        clp$ = "Pckg" & vbTab & "Package Name" & vbTab & "Grp" & vbTab & "P'csr Date" & vbTab & "No" & vbTab & "Note" & vbTab & ""
        Call CLEARHGrid(grdPackage, clp$)
    End If
   
' Clear any existing rows from grid
    Do Until grdPackage.Rows <= 2
        grdPackage.RemoveItem (1)
    Loop
   
    If lstPckg.ListCount < 2 Then Exit Sub
    
    srchStr1$ = ""
    
    For i = 1 To lstPckg.ListCount - 1
        If lstPckg.Selected(i) = True Or lstPckg.Selected(0) = True Then
            'if item selected or 'ALL' selected
            srchStr1$ = srchStr1$ & lstPckg.ItemData(i) & ", "
        End If
    Next i
    
    If Len(srchStr1$) < 1 Then Exit Sub
    
    srchStr1$ = mId(srchStr1$, 1, Len(srchStr1$) - 2)

    If lstDepDates.ListCount < 2 Then Exit Sub
    
    srchStr2$ = ""
    
    For i = 1 To lstDepDates.ListCount - 1
        If lstDepDates.Selected(i) = True Or lstDepDates.Selected(0) = True Then
            'if item selected or 'ALL' selected
            srchStr2$ = srchStr2$ & lstDepDates.ItemData(i) & ", "
        End If
    Next i
    
    If Len(srchStr2$) < 1 Then Exit Sub
    
    srchStr2$ = mId(srchStr2$, 1, Len(srchStr2$) - 2)
    
' Populate grid

    If changeType$ = "Status" Then
        grdPackage.Cols = 13
        grdPackage.ColWidth(0) = 200
        grdPackage.ColWidth(mint_package_id) = 700
        grdPackage.ColWidth(mint_package_desc) = 1850
        grdPackage.ColWidth(mint_group_id) = 400
       grdPackage.ColWidth(mint_group_desc) = 800
'       grdPackage.ColWidth(mint_group_desc) = 400
        grdPackage.ColWidth(mint_tour_id) = 1
'        grdPackage.ColWidth(mint_tour_id) = 400
        grdPackage.ColWidth(mint_tour_date) = 1
        grdPackage.ColWidth(mint_comb_desc) = 1650
        grdPackage.ColAlignment(mint_comb_desc) = 1
        grdPackage.ColWidth(mint_comb_status) = 1
        grdPackage.ColWidth(mint_comb_statusdesc) = 1100
        grdPackage.ColWidth(mint_curr_status) = 1100
        grdPackage.ColWidth(mint_new_status) = 1100
        'KC Mo2 2679, 12 May 2008
        'Add a column to store override value
        grdPackage.ColWidth(mint_pre_status_override) = 1
        grdPackage.ColWidth(mint_precursor) = 1
        grdPackage.RowHeightMin = 315
        txtSQL$ = "SELECT 0, Package_ID, pckg_description, group_id, group_desc, tour_id, tour_date,'','','',sale_status_desc,'', 0, precursor FROM tour_status_view WHERE package_id IN (" & srchStr1$ & ") AND group_id IN (" & srchStr2$ & ") AND tour_id = " & cmbTour.ItemData(cmbTour.ListIndex) & " ORDER BY group_id, pckg_description"
        clp$ = "Pckg" & vbTab & "Package Name" & vbTab & "Grp" & vbTab & "P'csr Date" & "" & vbTab & "" & vbTab & "" & vbTab & "Comb Tour" & vbTab & "" & vbTab & "Comb Status" & vbTab & "Curr Status" & vbTab & "New Status"
    
    ElseIf changeType$ = "Notes" Then
        cmbStatus.Visible = False
        grdPackage.Cols = 8
        grdPackage.ColWidth(0) = 200
        grdPackage.ColWidth(1) = 700
        grdPackage.ColWidth(2) = 4200
        grdPackage.ColWidth(3) = 500
        grdPackage.ColWidth(4) = 900
        grdPackage.ColWidth(5) = 1
        grdPackage.ColWidth(6) = 1600
        grdPackage.ColWidth(7) = 1
        grdPackage.ColWidth(8) = 1
        grdPackage.RowHeightMin = 315
        txtSQL$ = "SELECT 0, Package_ID, pckg_description, group_id, group_desc, tour_note_id, tour_note_desc, tour_id, tour_date FROM tour_note_view WHERE package_id IN (" & srchStr1$ & ") AND group_id IN (" & srchStr2$ & ") ORDER BY group_id, pckg_description"
        clp$ = "Pckg" & vbTab & "Package Name" & vbTab & "Grp" & vbTab & "P'csr Date" & vbTab & "No" & vbTab & "Note" & vbTab & ""
    End If
        
    grdPackage.Redraw = False
    
    Call LoadHGrid(grdPackage, txtSQL$, clp$)
    
    ' Version 1.3 Code
        
        If changeType$ = "Status" Then
'            txtSQL$ = "SELECT * FROM vw_statuscomb_sub1 WHERE ((package_id = 987987))"
            txtSQL$ = "SELECT * FROM vw_statuscomb_sub1 WHERE "
                
                txtSQL4$ = ""
                txtSQL5$ = ""
                txtSQL6$ = ""
                txtSQL7$ = ""
                
                For i = 1 To grdPackage.Rows - 1
                    
                    If InStr(txtSQL4$, "/" & grdPackage.TextMatrix(i, mint_package_id) & "?") = 0 Then
                        If txtSQL5$ <> "" Then
                            txtSQL5$ = txtSQL5$ & ","
                        End If
                        txtSQL5$ = txtSQL5$ & grdPackage.TextMatrix(i, mint_package_id)
                        txtSQL4$ = txtSQL4$ & "/" & grdPackage.TextMatrix(i, mint_package_id) & "?"
                    End If
                    
                    If InStr(txtSQL6$, "/" & Format(grdPackage.TextMatrix(i, mint_tour_date), gDateFmt) & "?") = 0 Then
                        If txtSQL7$ <> "" Then
                            txtSQL7$ = txtSQL7$ & ","
                        End If
                        txtSQL7$ = txtSQL7$ & "'" & Format(grdPackage.TextMatrix(i, mint_tour_date), gDateFmt) & "'"
                        txtSQL6$ = txtSQL6$ & "/" & Format(grdPackage.TextMatrix(i, mint_tour_date), gDateFmt) & "?"
                    End If
                Next
                
                txtSQL$ = txtSQL$ & "(package_id IN (" & txtSQL5$ & ")) AND (tour_date IN(" & txtSQL7$ & "))"
                
                rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
                
                If rcds& > 0 Then
                    Do Until RECSET(0).EOF
                        For i = 1 To grdPackage.Rows - 1
                            If grdPackage.TextMatrix(i, mint_package_id) = RECSET(0)("package_id") And _
                                grdPackage.TextMatrix(i, mint_tour_date) = Format(RECSET(0)("tour_date"), gDateFmt) And _
                                grdPackage.TextMatrix(i, mint_tour_id) <> RECSET(0)("pcsr_tour_id") Then
    
                                    If grdPackage.TextMatrix(i, mint_comb_status) = "" Or grdPackage.TextMatrix(i, mint_comb_status) < RECSET(0)("pcsr_sale_status") Then
                                        grdPackage.TextMatrix(i, mint_comb_desc) = Format(RECSET(0)("pcsr_tour_date"), "ddmmmyy") & " - " & RECSET(0)("pcsr_desc")
                                        grdPackage.TextMatrix(i, mint_comb_status) = RECSET(0)("pcsr_sale_status")
                                        grdPackage.TextMatrix(i, mint_comb_statusdesc) = RECSET(0)("pcsr_sale_status_desc")
                                    End If
                            End If
                        Next
                       
                        RECSET(0).MoveNext
                    Loop
                End If
        End If
    
    grdPackage.Redraw = True
    
    cmdSave.enabled = prvModify

End Sub


Private Sub Form_Activate()
    On Error Resume Next
    
    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If
End Sub

Private Sub Form_Load()

    mint_comb_desc = 7
    mint_comb_status = 8
    mint_comb_statusdesc = 9
    mint_curr_status = 10
    mint_group_id = 3
    mint_group_desc = 4
    mint_new_status = 11
    mint_package_id = 1
    mint_package_desc = 2
    mint_tour_id = 5
    mint_tour_date = 6
    mint_pre_status_override = 12
    mint_precursor = 13

    txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'season' AND id > 0 ORDER BY id"
    Call LoadBox(cmbSeason, txtSQL$, 0)
    'Default to current year
    Call ChooseText_Partial(cmbSeason, CStr(Year(Now)))
    
    txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'package sale status' and id> 0 ORDER BY id"
    Call LoadBox_wText(cmbStatus, txtSQL$, -1, "")
    
    txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'tour note' and id> 0 ORDER BY id"
    Call LoadBox_wText(lstNotes, txtSQL$, 0, "All")
    
    cmbStatus.Visible = False
    lstNotes.Visible = False
    frmNotes.Visible = False
    
    'KC 6/12/2002
    'Default settings
    chkPrecursor.Value = vbChecked
    chkAllVariation.Value = vbChecked

    cmdSave.enabled = prvModify
    
    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
End Sub

Private Sub grdPackage_EnterCell()
    If prvModify Then
        If (changeType$ = "Status" And grdPackage.col = mint_new_status And grdPackage.row > 0) Then
            cmbStatus.Left = grdPackage.CellLeft + grdPackage.Left
            cmbStatus.Top = grdPackage.CellTop + grdPackage.Top
            cmbStatus.width = grdPackage.cellwidth
            cmbStatus.enabled = True
            cmbStatus.Visible = True
            cmdSave.enabled = True
        Else
            cmbStatus.Visible = False
            cmdSave.enabled = False
        End If
    End If
End Sub

Private Sub grdPackage_GotFocus()
    
    Call grdPackage_EnterCell
    
End Sub


Private Sub lstDepDates_Click()
Dim i As Integer

    If lstDepDates.ListIndex = 0 Then
        For i = 1 To lstDepDates.ListCount - 1
            lstDepDates.Selected(i) = False
        Next i
    ElseIf lstDepDates.Selected(lstDepDates.ListIndex) = True And lstDepDates.Selected(0) = True Then
        lstDepDates.Selected(0) = False
    End If

End Sub

Private Sub lstPckg_Click()
Dim i As Integer

    If lstPckg.ListIndex = 0 Then
        For i = 1 To lstPckg.ListCount - 1
            lstPckg.Selected(i) = False
        Next i
    ElseIf lstPckg.Selected(lstPckg.ListIndex) = True And lstPckg.Selected(0) = True Then
        lstPckg.Selected(0) = False
    End If

End Sub

Private Sub lstPckg_GotFocus()
    lstPckg.width = 8000
End Sub

Private Sub lstPckg_LostFocus()
    lstPckg.width = lstDepDates.width
'    lstPckg_wide = False
'    cmdWide.Caption = "< >"
End Sub

Private Sub optNotes_Click()
Dim i As Integer
    lstNotes.Visible = True
    frmNotes.Visible = True
    
    'KC Mod 2359, 24 May 2007
    'clear notes selection box
    For i = 1 To lstNotes.ListCount - 1
        lstNotes.Selected(i) = False
    Next i
    
End Sub

Private Sub optStatus_Click()

    lstNotes.Visible = False
    frmNotes.Visible = False
    

End Sub
