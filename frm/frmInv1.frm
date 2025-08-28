VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmInv1 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Release Allotments / Inventory"
   ClientHeight    =   9456
   ClientLeft      =   2988
   ClientTop       =   1092
   ClientWidth     =   5928
   ForeColor       =   &H80000008&
   Icon            =   "frmInv1.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   9456
   ScaleWidth      =   5928
   ShowInTaskbar   =   0   'False
   Begin VB.CheckBox chkAlltSoldOver 
      Caption         =   "Exclude allotment codes that have a current of zero and sold over > 0"
      Height          =   492
      Left            =   2400
      TabIndex        =   32
      Top             =   8040
      Width           =   3132
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "Search"
      Height          =   375
      Left            =   4440
      TabIndex        =   7
      Top             =   2760
      Width           =   1215
   End
   Begin VB.Frame fmeDates 
      Height          =   975
      Left            =   120
      TabIndex        =   31
      Top             =   6480
      Width           =   1695
      Begin VB.OptionButton optDate 
         Caption         =   "Release Date"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   9
         Top             =   240
         Value           =   -1  'True
         Width           =   1335
      End
      Begin VB.OptionButton optDate 
         Caption         =   "Allotment Date"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   10
         Top             =   600
         Width           =   1455
      End
   End
   Begin VB.ComboBox cmbLocState 
      Height          =   315
      Left            =   1680
      TabIndex        =   6
      Tag             =   "state_id"
      Text            =   "cmbLocState"
      Top             =   2400
      Width           =   2535
   End
   Begin VB.ComboBox cmbLocCountry 
      Height          =   315
      Left            =   1680
      TabIndex        =   5
      Tag             =   "country_id"
      Text            =   "cmbLocCountry"
      Top             =   2040
      Width           =   4095
   End
   Begin VB.Frame fmeSort 
      Caption         =   "Sort By :"
      Height          =   975
      Left            =   120
      TabIndex        =   28
      Top             =   7560
      Width           =   2175
      Begin VB.OptionButton optSort 
         Caption         =   "Allotment"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   13
         Top             =   240
         Width           =   1335
      End
      Begin VB.OptionButton optSort 
         Caption         =   "Date"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   14
         Top             =   600
         Width           =   1095
      End
   End
   Begin VB.ListBox lstReport 
      ForeColor       =   &H00800000&
      Height          =   624
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   4695
   End
   Begin VB.Frame fmeCutoff 
      Caption         =   "Cutoff Type"
      Height          =   975
      Left            =   120
      TabIndex        =   25
      Top             =   7560
      Width           =   2175
      Begin VB.OptionButton optCut 
         Caption         =   "Final"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   27
         Top             =   600
         Width           =   1095
      End
      Begin VB.OptionButton optCut 
         Caption         =   "Preliminary"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   26
         Top             =   240
         Width           =   1335
      End
   End
   Begin VB.ComboBox cmbDept 
      Height          =   315
      Left            =   1680
      TabIndex        =   3
      Text            =   "cmbDept"
      Top             =   1320
      Width           =   4095
   End
   Begin VB.ComboBox cmbOffice 
      Height          =   315
      Left            =   1680
      TabIndex        =   2
      Text            =   "cmbOffice"
      Top             =   960
      Width           =   4095
   End
   Begin VB.CheckBox chkAllt 
      Caption         =   "&Exclude allotment codes that have a Current and Group Allotment equal to zero"
      Height          =   492
      Left            =   2400
      TabIndex        =   15
      Top             =   7560
      Width           =   3372
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   0
      ScaleHeight     =   612
      ScaleWidth      =   5928
      TabIndex        =   22
      Top             =   8844
      Width           =   5925
      Begin VB.CommandButton btnAdm 
         Caption         =   "&Print"
         Height          =   375
         Index           =   0
         Left            =   240
         Style           =   1  'Graphical
         TabIndex        =   16
         Top             =   120
         Width           =   1215
      End
      Begin VB.CommandButton btnAdm 
         Caption         =   "&Release"
         Enabled         =   0   'False
         Height          =   375
         Index           =   2
         Left            =   1920
         Style           =   1  'Graphical
         TabIndex        =   17
         Top             =   120
         Width           =   1215
      End
      Begin VB.CommandButton btnAdm 
         Caption         =   "&Cancel"
         Height          =   375
         Index           =   4
         Left            =   3960
         Style           =   1  'Graphical
         TabIndex        =   18
         Top             =   120
         Width           =   1215
      End
   End
   Begin MSComCtl2.DTPicker DTPick 
      Height          =   315
      Index           =   0
      Left            =   2520
      TabIndex        =   11
      Top             =   6840
      Width           =   1335
      _ExtentX        =   2350
      _ExtentY        =   550
      _Version        =   393216
      CustomFormat    =   "dd MMM yyyy"
      Format          =   86638595
      CurrentDate     =   36815
   End
   Begin VB.ListBox lstAll 
      ForeColor       =   &H00800000&
      Height          =   3120
      Left            =   120
      MultiSelect     =   2  'Extended
      TabIndex        =   8
      Top             =   3240
      Width           =   5655
   End
   Begin VB.ComboBox cmbInv 
      Height          =   315
      Left            =   1680
      TabIndex        =   4
      Text            =   "cmbInv"
      Top             =   1680
      Width           =   4095
   End
   Begin MSComCtl2.DTPicker DTPick 
      Height          =   315
      Index           =   1
      Left            =   4440
      TabIndex        =   12
      Top             =   6840
      Width           =   1335
      _ExtentX        =   2350
      _ExtentY        =   550
      _Version        =   393216
      CustomFormat    =   "dd MMM yyyyy"
      Format          =   86638595
      CurrentDate     =   36815
   End
   Begin VB.Label lblState 
      Alignment       =   1  'Right Justify
      Caption         =   "Supplier State"
      Height          =   255
      Left            =   240
      TabIndex        =   30
      Top             =   2460
      Width           =   1335
   End
   Begin VB.Label lblCountry 
      Alignment       =   1  'Right Justify
      Caption         =   "Supplier Country"
      Height          =   255
      Left            =   120
      TabIndex        =   29
      Top             =   2100
      Width           =   1455
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      Caption         =   "Department:"
      Height          =   255
      Left            =   120
      TabIndex        =   24
      Top             =   1350
      Width           =   1335
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Office:"
      Height          =   255
      Left            =   120
      TabIndex        =   23
      Top             =   990
      Width           =   1335
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      Caption         =   "&Available Allotments:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   19
      Tag             =   "1"
      Top             =   3000
      Width           =   1575
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      Caption         =   "Inventory &Pool:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   0
      Tag             =   "1"
      Top             =   1680
      Width           =   1335
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      Caption         =   "From:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   3
      Left            =   1920
      TabIndex        =   20
      Tag             =   "1"
      Top             =   6840
      Width           =   495
   End
   Begin VB.Label lbl 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      Caption         =   "To :"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   10
      Left            =   4080
      TabIndex        =   21
      Tag             =   "1"
      Top             =   6840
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
         Caption         =   "&Release Allotments"
         Index           =   2
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Cancel"
         Index           =   4
      End
   End
End
Attribute VB_Name = "frmInv1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' dc-mod #1615 2013-08-21 Inventory Status Rpt incl over allotment to be exportable in Excel

Option Explicit

Dim Loading     As Boolean

Private Sub btnAdm_Click(Index As Integer)
    Call flemnu_Click(Index)
End Sub
Private Sub cmbInv_LostFocus()
    If Not ChooseText_Partial(cmbInv, cmbInv.Text) Then
        cmbInv.ListIndex = 0
    End If
End Sub

Private Sub cmbLocCountry_Change()
    cmbLocState.clear
    cmbLocState.AddItem "[All]", 0
    cmbLocState.ListIndex = 0
End Sub

Private Sub cmbLocCountry_Click()
Dim txtSQL As String
    
    cmbLocState.clear
    cmbLocState.AddItem "[All]", 0
    cmbLocState.ListIndex = 0
    
    If cmbLocCountry.ListIndex < 0 Then Exit Sub
    txtSQL$ = "SELECT state_id, state_name FROM dbo.state (nolock) WHERE country_id = " & cmbLocCountry.ItemData(cmbLocCountry.ListIndex) & " ORDER BY state_name"
    Call LoadBox_wText(cmbLocState, txtSQL$, 0, "[All]")
    
End Sub

Private Sub cmbLocCountry_LostFocus()
    If Not ChooseText_Partial(cmbLocCountry, cmbLocCountry.Text) Then
        cmbLocCountry.ListIndex = 0
    End If
End Sub

Private Sub cmbLocState_LostFocus()
    If Not ChooseText_Partial(cmbLocState, cmbLocState.Text) Then
        cmbLocState.ListIndex = 0
    End If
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

Private Sub cmdSearch_Click()
    Dim txtSQL$
    
    If Loading = True Then Exit Sub

    txtSQL$ = "SELECT DISTINCT 0, allotment_id + ' --- ' + description, allotment_id FROM dbo.inventory_view (nolock) WHERE allotment_id <> '0'"
    If cmbInv.ListIndex > 0 Then
        txtSQL$ = txtSQL$ & " AND inventory_id = " & cmbInv.ItemData(cmbInv.ListIndex)
    End If
    
    If cmbDept.ListIndex > 0 Then
        txtSQL$ = txtSQL$ & " AND department_id = " & Me.cmbDept.ItemData(Me.cmbDept.ListIndex)
    End If
    
    If cmbOffice.ListIndex > 0 Then
        txtSQL$ = txtSQL$ & " AND office_id = " & Me.cmbOffice.ItemData(Me.cmbOffice.ListIndex)
    End If
    
    If cmbLocCountry.ListIndex > 0 Then
        txtSQL$ = txtSQL$ & " AND country_id = " & cmbLocCountry.ItemData(cmbLocCountry.ListIndex)
    End If
    
    If cmbLocState.ListIndex > 0 Then
        txtSQL$ = txtSQL$ & " AND state_id = " & cmbLocState.ItemData(cmbLocState.ListIndex)
    End If
    
    txtSQL$ = txtSQL$ & " ORDER BY allotment_id"
    Call LoadBox(lstAll, txtSQL$, 0)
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
    ReDim param(0)


    Select Case Index
    Case 0:  'run report
        If lstAll.ListCount <= 0 Then
            Call MsgBox("You must select an Allotment to Run a Report.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        If Not IsDate(DTPick(0).Value) Or Not IsDate(DTPick(1).Value) Then
            Call MsgBox("Enter valid DATES before Continuing.", vbExclamation, GetAppTitle)
            Exit Sub
        End If

        frmTxt$ = ""
        'convert date formats to crystal rpts date format
        stDate = "Date(" & Year(DTPick(0).Value) & ", " & Month(DTPick(0).Value) & ", " & day(DTPick(0).Value) & ")"
        EDate = "Date(" & Year(DTPick(1).Value) & ", " & Month(DTPick(1).Value) & ", " & day(DTPick(1).Value) & ")"
        
        If Me.Tag = "R" Then    'Release
            ' 1704 KT - Rooming Lists to generate for Pre/Post even if on allotment
            ' Had to convert this code to call a stored procedure (usp_InventoryRelease) because temp tables are required to calculate the Sold Over column.
            ' A new Crystal report (InventoryRelease.rpt) also has to be created.
            stDate = Format$(DTPick(0).Value, "DD MMM YY")
            EDate = Format$(DTPick(1).Value, "DD MMM YY")
            ReDim param(13)
            param(1) = stDate ' Start date
            param(2) = EDate ' End date
            If pOffice > 0 Then ' Is there an Office
                param(3) = pOffice
            Else
                param(3) = ""
            End If
            If pDept > 0 Then ' Is there an department
                param(4) = pDept
            Else
                param(4) = ""
            End If

            AllotID = "" ' Are there allotments
            For i = 0 To lstAll.ListCount - 1
                If lstAll.Selected(i) = True Then
                    If Len(AllotID) = 0 Then
                        AllotID = "'" & Trim$(Left$(lstAll.List(i), InStr(lstAll.List(i), "---") - 1)) & "'"
                    Else
                        AllotID = AllotID & ", '" & Trim$(Left$(lstAll.List(i), InStr(lstAll.List(i), "---") - 1)) & "'"
                    End If
                End If
            Next i
            
            If Len(AllotID) > 0 Then
                param(5) = Replace(AllotID, "'", "")
            Else
                param(5) = ""
            End If
                
            If chkAllt.Value = vbChecked Then ' 0 = Show all, 1 = Exclude allotment codes that have a Current or Group Allot greater than zero
                param(6) = 1
            Else
                param(6) = 0
            End If
            
            If chkAlltSoldOver = vbChecked Then ' 0 = Show over allot column, 1 = Exclude allotment codes that only have Sold Over Allotment
                 param(7) = 1
            Else
                param(7) = 0
            End If
                       
            If optDate(0).Value = True Then
                param(8) = 0 'Run by Release Date
            Else
                param(8) = 1 'Run by Allotment Date
            End If
            
            If optCut(0).Value = True Then
                param(9) = 0 ' Preliminary
            Else
                param(9) = 1 ' Final
            End If
            
            param(10) = cmbLocCountry.ItemData(cmbLocCountry.ListIndex)
            param(11) = cmbLocState.ItemData(cmbLocState.ListIndex)
            param(12) = cmbInv.ItemData(cmbInv.ListIndex)
            param(13) = cmbInv.Text
            
            rptTitle = "Inventory Release Report"
            rptName = gRPTDIR & "InventoryRelease.rpt"

        ElseIf Me.Tag = "S" Then
            ' dc-mod #1615
            frmTxt$ = "{inventory_view.allotment_date} in " & stDate & " to " & EDate
            If pOffice > 0 Then
                frmTxt$ = frmTxt$ & " AND {inventory_view.office_id} = " & pOffice
            End If
            If pDept > 0 Then
                frmTxt$ = frmTxt$ & " AND {inventory_view.department_id} = " & pDept
            End If
            If cmbLocCountry.ListIndex > 0 Then
                frmTxt$ = frmTxt$ & " AND {inventory_view.country_id} = " & cmbLocCountry.ItemData(cmbLocCountry.ListIndex)
            End If
            If cmbLocState.ListIndex > 0 Then
                frmTxt$ = frmTxt$ & " AND {inventory_view.state_id} = " & cmbLocState.ItemData(cmbLocState.ListIndex)
            End If
            If cmbInv.ListIndex > 0 Then
                frmTxt$ = frmTxt$ & " AND {inventory_view.inventory_id} = " & cmbInv.ItemData(cmbInv.ListIndex)
            End If
            AllotID = ""
            For i = 0 To lstAll.ListCount - 1
                If lstAll.Selected(i) = True Then
                    If Len(AllotID) = 0 Then
                        AllotID = Trim$(Left$(lstAll.List(i), InStr(lstAll.List(i), "---") - 1))
                    Else
                        AllotID = AllotID & "," & Trim$(Left$(lstAll.List(i), InStr(lstAll.List(i), "---") - 1))
                    End If
                End If
            Next i
            If Len(AllotID) <= 0 Then
                Call MsgBox("You must select an Allotment to Print Report.", vbExclamation, GetAppTitle)
                Exit Sub
            ElseIf Len(AllotID) > 500 Then
                Call MsgBox("Inventory selection cannot be more than 500 characters.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            If Len(AllotID) > 0 Then
                frmTxt$ = frmTxt$ & " AND {inventory_view.allotment_id} in [" & AllotID & "]"
            End If
            If chkAllt.Value = vbChecked Then
                frmTxt$ = frmTxt$ & " AND ({inventory_view.current_allotment} > 0 OR {inventory_view.groups_allotment} > 0)"
            End If
            ReDim param(8)
            frmTxt$ = ""
            Dim pool1, pool2
            param(1) = Format(DTPick(0).Value, gDateFmt)
            param(2) = Format(DTPick(1).Value, gDateFmt)
            param(3) = CStr(pOffice)
            param(4) = CStr(pDept)
            If Len(AllotID) <= 254 Then
                pool1 = AllotID
                pool2 = ""
            Else
                pool1 = Left$(AllotID, 254)
                pool2 = mId$(AllotID, 255, Len(AllotID) - 254)
            End If
            param(5) = pool1
            param(6) = pool2
            If lstReport.Selected(0) = True Then
                rptTitle = "Inventory Status Report"
                If optSort(0).Value = True Then
                    rptName = gRPTDIR & "inv_status_sp.rpt"
                ElseIf optSort(1).Value = True Then
                    rptName = gRPTDIR & "inv_status_datesort_sp.rpt"
                Else
                    rptName = gRPTDIR & "inv_status_sp.rpt"
                End If
                param(8) = 0
            ElseIf lstReport.Selected(1) = True Then
                rptTitle = "Inventory Status Report - Incl. W/L & OA"
                If optSort(0).Value = True Then
                    rptName = gRPTDIR & "inv_status_oallot_sp.rpt"
                ElseIf optSort(1).Value = True Then
                    rptName = gRPTDIR & "inv_status_oallot_datesort_sp.rpt"
                Else
                    rptName = gRPTDIR & "inv_status_oallot_sp.rpt"
                End If
                param(8) = 1
            End If
            If chkAllt.Value = vbChecked Then
                param(7) = 1
            Else
                param(7) = 0
            End If
            ' end
        End If
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    Case 2:     'Release
        If lstAll.ListCount <= 0 Then
            Call MsgBox("You must select an Allotment to Release.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        If DTPick(0).Value > DTPick(1).Value Then
            Call MsgBox("Enter valid DATES before Continuing.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
                
        txtSQL$ = "SELECT allotment_id, allotment_date, current_allotment, allotment_sold, release_no, release_action, allotment_status, release_type FROM inventory_view WHERE "
        txtSQL$ = txtSQL$ & "inventory_view.allotment_date >= inventory_view.release_begin_date AND inventory_view.allotment_date <= inventory_view.release_end_date AND "
        txtSQL$ = txtSQL$ & "inventory_view.allotment_date BETWEEN DATEADD(day, cutoff_days, '" & Format(DTPick(0).Value, "Short Date") & "') AND DATEADD(day, cutoff_days, '" & Format(DTPick(1).Value, "Short Date") & "')"
        txtSQL$ = txtSQL$ & " AND allotment_status <> 'C'"
        If cmbInv.ListIndex > 0 Then
            txtSQL$ = txtSQL$ & " AND inventory_view.inventory_id = " & cmbInv.ItemData(cmbInv.ListIndex)
        End If
        txtSQL$ = txtSQL$ & " ORDER BY allotment_id, allotment_date"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            gDB.BeginTrans
            Do Until RECSET(0).EOF
                If RECSET(0)("release_type") = "#" Then
                    If (RECSET(0)("current_allotment") - Int(RECSET(0)("release_no")) * 100) > RECSET(0)("allotment_sold") Then
                        newAllot = (RECSET(0)("release_no") * 100) + RECSET(0)("allotment_sold")
                    Else
                        newAllot = RECSET(0)("current_allotment")
                    End If
                Else    'release type = "%"
                    newAllot = RECSET(0)("current_allotment") - Int((RECSET(0)("current_allotment") - RECSET(0)("allotment_sold")) * RECSET(0)("release_no")) 'kc 23/1/02
                End If
                
                txtSQL$ = ""
                If RECSET(0)("release_action") = "C" Then
                    txtSQL$ = "UPDATE inventory_detail SET current_allotment = " & newAllot & ", allotment_status = '" & RECSET(0)("release_action") & "' WHERE allotment_id = '" & RECSET(0)("allotment_id") & "' AND allotment_date = '" & RECSET(0)("allotment_date") & "'"
                ElseIf RECSET(0)("release_action") = "R" Then
                    If (RECSET(0)("allotment_status") = "W" Or RECSET(0)("allotment_status") = "O") Then
                        txtSQL$ = "UPDATE inventory_detail SET current_allotment = " & newAllot & ", allotment_status = '" & RECSET(0)("release_action") & "' WHERE allotment_id = '" & RECSET(0)("allotment_id") & "' AND allotment_date = '" & RECSET(0)("allotment_date") & "'"
                    Else
                        txtSQL$ = "UPDATE inventory_detail SET current_allotment = " & newAllot & " WHERE allotment_id = '" & RECSET(0)("allotment_id") & "' AND allotment_date = '" & RECSET(0)("allotment_date") & "'"
                    End If
                ElseIf RECSET(0)("release_action") = "W" Then
                    If RECSET(0)("allotment_status") = "O" Then
                        txtSQL$ = "UPDATE inventory_detail SET current_allotment = " & newAllot & ", allotment_status = '" & RECSET(0)("release_action") & "' WHERE allotment_id = '" & RECSET(0)("allotment_id") & "' AND allotment_date = '" & RECSET(0)("allotment_date") & "'"
                    Else
                        txtSQL$ = "UPDATE inventory_detail SET current_allotment = " & newAllot & " WHERE allotment_id = '" & RECSET(0)("allotment_id") & "' AND allotment_date = '" & RECSET(0)("allotment_date") & "'"
                    End If
                End If
                If Len(txtSQL$) > 0 Then
                    If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                End If
                RECSET(0).MoveNext
            Loop
            gDB.CommitTrans
            Call MsgBox("Allotments have been successfully Released.", vbExclamation, GetAppTitle)
            gCHANGE = True
        End If
    Case 4:   'cancel
        Unload Me
    End Select
    
    Exit Sub
    
End Sub

Private Sub Form_Activate()
    If Me.Tag = "S" Then
        lstReport.Visible = True
        fmeCutoff.Visible = False
        fmeSort.Visible = True
        lblCountry.Visible = False
        cmbLocCountry.Visible = False
        lblState.Visible = False
        cmbLocState.Visible = False
        fmeDates.Visible = False
    ElseIf Me.Tag = "R" Then
        lstReport.Visible = False
        fmeSort.Visible = False
        lblCountry.Visible = True
        cmbLocCountry.Visible = True
        lblState.Visible = True
        cmbLocState.Visible = True
        fmeDates.Visible = True
    End If
End Sub

Private Sub Form_Load()
Dim i As Integer
Dim txtSQL$

    Loading = True
    
    'Load report list
    lstReport.clear
    lstReport.AddItem "Inventory Status Report", 0
    lstReport.AddItem "Inventory Status Report - Incl. W/L & OA", 1
        
    lstReport.Selected(0) = True
    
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
    
    txtSQL$ = "SELECT DISTINCT inventory_id, description FROM inventory WHERE allotment_id = '0' ORDER BY description"
    Call LoadBox_wText(cmbInv, txtSQL$, 0, vALL)
    
    txtSQL$ = "SELECT country_id, rtrim(country_name) FROM dbo.country (nolock) ORDER by country_name"
    Call LoadBox_wText(cmbLocCountry, txtSQL$, 0, vALL)
    
    optCut(0).Value = True
    optSort(0).Value = True
    
    cmbLocState.clear
    cmbLocState.AddItem "[All]", 0
    cmbLocState.ListIndex = 0
    
    Loading = False
    
    'cmbInv_Click
    Call cmdSearch_Click
    
End Sub

Private Sub lstReport_Click()
    'If lstReport.Selected(0) = True Then
    '    fmeCutoff.Visible = True
    'Else
    '    fmeCutoff.Visible = True
    'End If
End Sub
