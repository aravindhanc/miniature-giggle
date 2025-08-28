VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmRptOps1 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Report Viewer"
   ClientHeight    =   6420
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6870
   Icon            =   "FrmRptOps.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6420
   ScaleWidth      =   6870
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame frarpt 
      Caption         =   "Frame1"
      Height          =   4215
      Index           =   2
      Left            =   720
      TabIndex        =   37
      Top             =   1080
      Width           =   5895
      Begin Odyssey.ctlGetOfficeDept ctlGetOfficeDept1 
         Height          =   3615
         Left            =   240
         TabIndex        =   38
         Top             =   360
         Width           =   5535
         _ExtentX        =   9763
         _ExtentY        =   6376
      End
   End
   Begin VB.Frame frarpt 
      Caption         =   "Frame1"
      Height          =   4335
      Index           =   0
      Left            =   240
      TabIndex        =   1
      Top             =   1440
      Width           =   6255
      Begin VB.Frame Frame5 
         Caption         =   "Communication Status:"
         ForeColor       =   &H00000000&
         Height          =   1335
         Left            =   2520
         TabIndex        =   17
         Top             =   2880
         Width           =   3735
         Begin VB.CheckBox Check2 
            Caption         =   "Denied"
            Height          =   255
            Index           =   3
            Left            =   120
            TabIndex        =   36
            Top             =   960
            Width           =   3375
         End
         Begin VB.CheckBox Check2 
            Caption         =   "Complete"
            Height          =   255
            Index           =   2
            Left            =   120
            TabIndex        =   20
            Top             =   720
            Width           =   3495
         End
         Begin VB.CheckBox Check2 
            Caption         =   "Sent [Awaiting Followup] "
            Height          =   255
            Index           =   1
            Left            =   120
            TabIndex        =   19
            Top             =   480
            Width           =   3255
         End
         Begin VB.CheckBox Check2 
            Caption         =   "Request Needs To be Sent"
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   18
            Top             =   240
            Width           =   3255
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "Service Type(s):"
         ForeColor       =   &H00000000&
         Height          =   3375
         Left            =   120
         TabIndex        =   7
         Top             =   840
         Width           =   2295
         Begin VB.ListBox lstSuptype 
            Height          =   2760
            ItemData        =   "FrmRptOps.frx":000C
            Left            =   120
            List            =   "FrmRptOps.frx":000E
            Style           =   1  'Checkbox
            TabIndex        =   8
            Top             =   360
            Width           =   2055
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Allotment:"
         ForeColor       =   &H00000000&
         Height          =   735
         Left            =   2520
         TabIndex        =   9
         Top             =   840
         Width           =   3735
         Begin VB.TextBox txtallot 
            Height          =   315
            Left            =   120
            TabIndex        =   10
            Top             =   240
            Width           =   3495
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Confirmation Status:"
         ForeColor       =   &H00000000&
         Height          =   1095
         Left            =   2520
         TabIndex        =   11
         Top             =   1680
         Width           =   3735
         Begin VB.CheckBox Check1 
            Caption         =   "Cancelled"
            Height          =   255
            Index           =   4
            Left            =   120
            TabIndex        =   16
            Top             =   720
            Width           =   1215
         End
         Begin VB.CheckBox Check1 
            Caption         =   "Confirmed from Allotment"
            Height          =   255
            Index           =   3
            Left            =   1320
            TabIndex        =   15
            Top             =   480
            Width           =   2055
         End
         Begin VB.CheckBox Check1 
            Caption         =   "Wait List"
            Height          =   255
            Index           =   2
            Left            =   120
            TabIndex        =   14
            Top             =   480
            Width           =   975
         End
         Begin VB.CheckBox Check1 
            Caption         =   "Confirmed Over Allotment"
            Height          =   255
            Index           =   1
            Left            =   1320
            TabIndex        =   13
            Top             =   240
            Width           =   2175
         End
         Begin VB.CheckBox Check1 
            Caption         =   "On Request"
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   12
            Top             =   240
            Width           =   1215
         End
      End
      Begin VB.Frame Frm1 
         Caption         =   "Service Date(s)"
         Height          =   735
         Left            =   120
         TabIndex        =   2
         Top             =   0
         Width           =   6135
         Begin MSComCtl2.DTPicker dtprPt 
            Height          =   315
            Index           =   0
            Left            =   720
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   240
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   556
            _Version        =   393216
            CustomFormat    =   "d MMM yyyy "
            Format          =   56033283
            CurrentDate     =   37168
         End
         Begin MSComCtl2.DTPicker dtprPt 
            Height          =   315
            Index           =   1
            Left            =   3840
            TabIndex        =   6
            Top             =   240
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   556
            _Version        =   393216
            CustomFormat    =   "d MMM yyyy "
            Format          =   56033283
            CurrentDate     =   37168
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "From:"
            Height          =   255
            Left            =   120
            TabIndex        =   3
            Top             =   240
            Width           =   495
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "To:"
            Height          =   255
            Index           =   0
            Left            =   3120
            TabIndex        =   5
            Top             =   240
            Width           =   615
         End
      End
   End
   Begin VB.Frame frarpt 
      Caption         =   "Frame1"
      Height          =   4335
      Index           =   1
      Left            =   240
      TabIndex        =   21
      Top             =   1440
      Width           =   6255
      Begin VB.Frame Frame6 
         Height          =   4095
         Left            =   120
         TabIndex        =   22
         Top             =   -120
         Width           =   6015
         Begin VB.ListBox lstcondesc 
            Height          =   1425
            Left            =   480
            TabIndex        =   29
            Top             =   2520
            Width           =   5055
         End
         Begin VB.ListBox lstpakdesc 
            Height          =   1425
            Left            =   480
            TabIndex        =   28
            Top             =   480
            Width           =   5055
         End
         Begin VB.CommandButton cmddeldes 
            Caption         =   "Remove"
            Height          =   255
            Index           =   1
            Left            =   4680
            TabIndex        =   33
            Top             =   2280
            Width           =   735
         End
         Begin VB.CommandButton cmddeldes 
            Caption         =   "Remove"
            Height          =   255
            Index           =   0
            Left            =   4680
            TabIndex        =   32
            Top             =   240
            Width           =   735
         End
         Begin VB.CommandButton comddesc 
            Caption         =   "Add"
            Height          =   255
            Index           =   2
            Left            =   3840
            TabIndex        =   31
            Top             =   2280
            Width           =   735
         End
         Begin VB.CommandButton comddesc 
            Caption         =   "Add"
            Height          =   255
            Index           =   0
            Left            =   3840
            TabIndex        =   30
            Top             =   240
            Width           =   735
         End
         Begin VB.Label Label3 
            Caption         =   "Contract :"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   480
            TabIndex        =   24
            Top             =   2280
            Width           =   975
         End
         Begin VB.Label Label2 
            Caption         =   "Package :"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   480
            TabIndex        =   23
            Top             =   240
            Width           =   975
         End
      End
   End
   Begin MSComctlLib.TabStrip tbsRptOps 
      Height          =   4935
      Left            =   120
      TabIndex        =   0
      Tag             =   "o"
      Top             =   600
      Width           =   6615
      _ExtentX        =   11668
      _ExtentY        =   8705
      MultiRow        =   -1  'True
      HotTracking     =   -1  'True
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   3
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "General"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Office/Department"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Package/Contract"
            ImageVarType    =   2
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.ComboBox cmbCompany 
      Height          =   315
      Left            =   1200
      TabIndex        =   34
      Text            =   "cmbCompany"
      Top             =   120
      Width           =   5295
   End
   Begin VB.CommandButton cmdrpt 
      Caption         =   "&Print"
      Height          =   375
      Index           =   1
      Left            =   3960
      TabIndex        =   26
      Top             =   5880
      Width           =   1335
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Close"
      Height          =   375
      Left            =   5400
      TabIndex        =   27
      Top             =   5880
      Width           =   1335
   End
   Begin VB.CommandButton cmdrpt 
      Caption         =   "&View"
      Height          =   375
      Index           =   0
      Left            =   2520
      TabIndex        =   25
      Top             =   5880
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Company:"
      Height          =   255
      Index           =   1
      Left            =   0
      TabIndex        =   35
      Top             =   120
      Width           =   1095
   End
End
Attribute VB_Name = "frmRptOps1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Loading As Boolean
Dim txtSQL$

Private Sub cmdClose_Click()
    Unload Me
End Sub
Private Sub cmddeldes_Click(Index As Integer)
 Dim id$
 Dim getv As Boolean
 Dim i%, j%
 getv = False
 
 'Removing Items From the List
    If Index = 0 Then
          If lstpakdesc.ListCount > 0 Then
              For i = 0 To lstpakdesc.ListCount - 1
                 If lstpakdesc.Selected(i) = True Then getv = True: j = i
              Next i
              If getv = False Then MsgBox "Please Select an Item to be Deleted..", vbInformation, GetAppTitle
              If getv = True Then lstpakdesc.RemoveItem j: lstpakdesc.Refresh: Exit Sub
          End If
    Else
          If lstcondesc.ListCount > 0 Then
             For i = 0 To lstcondesc.ListCount - 1
                If lstcondesc.Selected(i) = True Then getv = True: j = i
             Next i
             If getv = False Then MsgBox "Please Select an Item to be Deleted..", vbInformation, GetAppTitle
             If getv = True Then lstcondesc.RemoveItem j: lstcondesc.Refresh: Exit Sub
          End If
    End If
End Sub
Private Sub cmdRpt_Click(Index As Integer)

Dim stDate As String, endDate As String, suptype As String
Dim stat As String, frmTxt As String, serv As String
Dim confirm As String, commun As String
Dim cstat As String, allot As String, packdesc As String
Dim conDesc As String
Dim i%
Dim frmGrpTxt$
Dim office  As String
Dim dept As String
Dim rptName As String
Dim rptTitle As String
Dim sort() As String
Dim subfrmTxt() As String
Dim param() As String

    'Intilializing Varibles
    frmTxt = ""
    stDate = ""
    endDate = ""
    suptype = ""
    stat = ""
    cstat = ""
    allot = ""
    serv = ""
    confirm = ""
    commun = ""
    packdesc = ""
    conDesc = ""

    office = Replace(Me.ctlGetOfficeDept1.GetSelectedOfficesKey, vbTab, ",")
    dept = Replace(Me.ctlGetOfficeDept1.GetSelectedDepartmentsKey, vbTab, ",")
    
    If dtprPt(0).Value > dtprPt(1).Value Then
        MsgBox "Start Date Can not be Greater than End Date.", vbInformation, GetAppTitle: Exit Sub
    End If
    
    If lstSupType.selCount <= 0 Then
        MsgBox "You must Select a Service Type.", vbInformation, GetAppTitle: Exit Sub
    End If
    
    stDate = "Date(" & Year(dtprPt(0).Value) & ", " & Month(dtprPt(0).Value) & ", " & day(dtprPt(0).Value) & " )"
    endDate = "Date(" & Year(dtprPt(1).Value) & ", " & Month(dtprPt(1).Value) & ", " & day(dtprPt(1).Value + 1) & ")"
'Supplier Type
    
    For i = 0 To lstSupType.ListCount - 1
         If lstSupType.Selected(i) = True Then
             suptype = suptype & "," & lstSupType.ItemData(i)
             serv = serv & "," & lstSupType.List(i)
         End If
    Next i
    
    suptype = mId(suptype, 2, Len(suptype))
    serv = mId(serv, 2, Len(serv))
    
    If Check1(0).Value = 1 Then
        stat = "," & 0
        confirm = "," & Check1(0).Caption
    End If
    If Check1(1).Value = 1 Then
        stat = stat & ", 1"
        confirm = confirm & "," & Check1(1).Caption
    End If
    If Check1(2).Value = 1 Then
        stat = stat & ", 2"
        confirm = confirm & "," & Check1(2).Caption
    End If
    If Check1(3).Value = 1 Then
        stat = stat & ", 3"
        confirm = confirm & "," & Check1(3).Caption
    End If
    If Check1(4).Value = 1 Then
        stat = stat & ", 4"
        confirm = confirm & "," & Check1(4).Caption
    End If
    stat = mId(stat, 2, Len(stat))
    confirm = mId(confirm, 2, Len(confirm))
    
    If Check2(0).Value = 1 Then
        cstat = ",'" & "RF" & "'"
        commun = "," & Check2(0).Caption
    End If
    If Check2(1).Value = 1 Then
        cstat = cstat & ",'" & "SF" & "'"
        commun = commun & "," & Check2(1).Caption
    End If
    If Check2(2).Value = 1 Then
        cstat = cstat & ",'" & "C" & "'"
        commun = commun & "," & Check2(2).Caption
    End If
    If Check2(3).Value = 1 Then
        cstat = cstat & ",'" & "D" & "'"
        commun = commun & "," & Check2(3).Caption
    End If
    
    cstat = mId(cstat, 2, Len(cstat))
    commun = mId(commun, 2, Len(commun))
              
    For i = 0 To lstpakdesc.ListCount - 1
        packdesc = packdesc & "," & lstpakdesc.ItemData(i)
    Next i
    packdesc = mId(packdesc, 2, Len(packdesc))
    
    For i = 0 To lstcondesc.ListCount - 1
        conDesc = conDesc & "," & lstcondesc.ItemData(i)
    Next i
    conDesc = mId(conDesc, 2, Len(conDesc))
    
    frmTxt = frmTxt & "{fit_trip_supplier_view.detail_date} >= " & stDate & " and  {fit_trip_supplier_view.detail_date} < " & endDate & " And  "
    If Len(Trim$(suptype)) > 0 Then
      frmTxt = frmTxt & "{ fit_trip_supplier_view.supplier_type} IN [" & suptype & "] and  "
    End If
    If Len(Trim$(stat)) > 0 Then
       frmTxt = frmTxt & " {fit_trip_supplier_view.pool_quantity }  IN [" & stat & " ] and "
    End If
    If Len(Trim$(cstat)) > 0 Then
       frmTxt = frmTxt & "{ fit_trip_supplier_view.cstat } IN [" & cstat & "] and "
    End If
    
    If Len(Trim$(packdesc)) > 0 Then
       frmTxt = frmTxt & "{fit_trip_supplier_view.package_id} in [" & packdesc & "] And "
    End If
    If Len(Trim$(conDesc)) > 0 Then
      frmTxt = frmTxt & "{fit_trip_supplier_view.contract_id} in [" & conDesc & "] and "
    End If
    frmTxt = frmTxt & "{fit_trip_supplier_view.pool_code}='" & Trim$(txtallot.Text) & "' and "
    frmTxt = frmTxt & "{fit_trip_supplier_view.office_id} IN [" & office & "] and "
    frmTxt = frmTxt & "{fit_trip_supplier_view.department_id} IN [" & dept & "] and "
    frmTxt = frmTxt & "{office.office_id} IN [" & office & "] and "
    frmTxt = frmTxt & "{department.department_id} IN [" & dept & "]"
    frmGrpTxt$ = ""
    
    If Index = 0 Then                   'Preview Button
            ReDim param(10)
            param(1) = CStr(Format(dtprPt(0).Value, gDateFmt))
            param(2) = CStr(Format(dtprPt(1).Value, gDateFmt))
            param(3) = CStr(serv)
            param(4) = CStr(commun)
            param(5) = CStr(confirm)
            param(6) = CStr(Trim$(txtallot.Text))
            param(7) = CStr(packdesc)
            param(8) = CStr(conDesc)
            param(9) = office
            param(10) = dept
            ReDim sort(0)
            ReDim subfrmTxt(0)

            rptName = gRPTDIR & "Opertn_to_do.Rpt"
            rptTitle = "Operations To Do Report"
            Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    ElseIf Index = 1 Then                   'Print Button
            ReDim param(8)
            param(1) = CStr(Format(dtprPt(0).Value, gDateFmt))
            param(2) = CStr(Format(dtprPt(1).Value, gDateFmt))
            param(3) = CStr(serv)
            param(4) = CStr(commun)
            param(5) = CStr(confirm)
            param(6) = CStr(Trim$(txtallot.Text))
            param(7) = CStr(packdesc)
            param(8) = CStr(conDesc)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            rptName = gRPTDIR & "opertn_to_do.Rpt"
            rptTitle = "Operation To Do Report"
            Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    End If

End Sub
Private Sub comddesc_Click(Index As Integer)
    Dim id      As Long
    Dim txtSQL$
    Dim i%
    Dim GetId   As Boolean
    Dim m       As VbMsgBoxResult
    Dim cib     As clsInputBox
    
  'Pulling Package
    If Index = 0 Then
        GetId = False
        With cib
            .BoxCaption = "Package"
            .BoxPromptText = "Enter the Package ID :"
            .BoxDataType = ibxLongInteger
            .ShowDataTypeDescription = False
            .InputBoxValue "", id, m
        End With
        If m <> vbCancel Then
            If id > 0 Then
                txtSQL = "select distinct package_id,pckg_description " & _
                    "from package_header where package_id=" & id
                If ATTEMPT(1, QUERY, txtSQL, False) > 0 Then
                  'Checking For Duplicate Entry
                    For i = 0 To lstpakdesc.ListCount - 1
                        If lstpakdesc.ItemData(i) = RECSET(1)("package_id") Then GetId = True
                    Next i
                    If GetId = True Then
                        MsgBox "This Package Already Exists In the List", vbInformation, GetAppTitle
                        Exit Sub
                    End If
                    Do Until RECSET(1).EOF
                        lstpakdesc.AddItem RECSET(1)("pckg_description")
                        lstpakdesc.ItemData(lstpakdesc.NewIndex) = RECSET(1)("package_id")
                        RECSET(1).MoveNext
                    Loop
                Else
                    MsgBox "This Package  does not Exist....", vbInformation, GetAppTitle
                    Exit Sub
                End If
            End If
        End If
  'Pulling Contract
    ElseIf Index = 2 Then
        GetId = False
        With cib
            .BoxCaption = "Contract"
            .BoxPromptText = "Enter the Contract ID :"
            .BoxDataType = ibxLongInteger
            .ShowDataTypeDescription = False
            .InputBoxValue "", id, m
        End With
        If m <> vbCancel Then
            If id > 0 Then
                txtSQL = "select distinct contract_id,description " & _
                    "from contract where contract_id=" & id
                If ATTEMPT(2, QUERY, txtSQL, False) > 0 Then
  'Checking For Duplicate Entry
                    For i = 0 To lstcondesc.ListCount - 1
                        If lstcondesc.ItemData(i) = RECSET(2)("contract_id") Then GetId = True
                    Next i
                    If GetId = True Then
                        MsgBox "This Contract Already Exists In the List", vbInformation, GetAppTitle
                        Exit Sub
                    End If
                    Do Until RECSET(2).EOF
                        lstcondesc.AddItem RECSET(2)("description")
                        lstcondesc.ItemData(lstcondesc.NewIndex) = RECSET(2)("contract_id")
                        RECSET(2).MoveNext
                    Loop
                Else
                     MsgBox "This Contract  does not Exist....", vbInformation, GetAppTitle
                     Exit Sub
                End If
            End If
        End If
    End If
End Sub
Private Sub Form_Activate()
    txtSQL$ = "SELECT company_code, office_id, department_id FROM users WHERE usr_id = '" & FixQuote(gUSRID) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        Call ChooseItem(cmbCompany, RECSET(0)("company_code"))
    End If
End Sub
Private Sub Form_Load()
    
    Dim txtSQL$
    Dim i   As Integer
    
    With Me.tbsRptOps.tabs
        .clear
        .Add 1, "GENERAL", "General"
        .Add 2, "OFFICE", "Office/Department"
        .Add 3, "PCKG", "Package/Contract"
    End With
        
    With Me.tbsRptOps
        For i = Me.fraRpt.LBound To Me.fraRpt.UBound
            Me.fraRpt(i).Left = .ClientLeft
            Me.fraRpt(i).Top = .ClientTop
            Me.fraRpt(i).width = .ClientWidth
            Me.fraRpt(i).height = .ClientHeight
            Me.fraRpt(i).Caption = ""
            Me.fraRpt(i).BorderStyle = vb6BorderStyleNone
        Next i
    End With
    
    Me.ctlGetOfficeDept1.ConnectionString = gDB.ConnectionString
    Loading = True
     
    'Pulling  Services like Hotel,Bus etc.
    txtSQL = "select id,description from lookup where type = 'CONTRACT TYPE' and id NOT IN (0, 3, 6, 9, 11) order by description"
    If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
        Do Until RECSET(0).EOF
            lstSupType.AddItem RECSET(0)("description")
            lstSupType.ItemData(lstSupType.NewIndex) = RECSET(0)("id")
            RECSET(0).MoveNext
        Loop
    End If

    txtSQL$ = "SELECT users.company_code, company_name FROM company, users WHERE company.company_code = users.company_code AND usr_id = '" & FixQuote(gUSRID) & "' ORDER BY company_name"
    Call LoadBox(cmbCompany, txtSQL$, 0)
    
    dtprPt(0).Value = Format(Now, gDateFmt)
    dtprPt(1).Value = Format(Now, gDateFmt)
    Check1(0).Value = vbChecked
    Check1(2).Value = vbChecked
    Check2(0).Value = vbChecked
    ShowTFrame "GENERAL"
    Loading = False
    
End Sub
Private Sub tbsRptOps_Click()
    ShowTFrame Me.tbsRptOps.SelectedItem.Key
End Sub
Private Sub ShowTFrame(selK As String)
    Dim i   As Integer
    For i = Me.fraRpt.LBound To Me.fraRpt.UBound
        Me.fraRpt(i).Visible = False
    Next i
    
    Select Case selK
        Case "GENERAL"
            fraRpt(0).Visible = True
        Case "OFFICE"
            fraRpt(2).Visible = True
        Case "PCKG"
            fraRpt(1).Visible = True
    End Select
End Sub
