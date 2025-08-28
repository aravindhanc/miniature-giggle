VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmProfitLossRpt 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Sales, Profit/Loss Reports"
   ClientHeight    =   4050
   ClientLeft      =   150
   ClientTop       =   720
   ClientWidth     =   5625
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4050
   ScaleWidth      =   5625
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fra 
      Caption         =   "Reservation"
      Height          =   1455
      Index           =   0
      Left            =   120
      TabIndex        =   12
      Top             =   1800
      Width           =   5415
      Begin VB.OptionButton Opt 
         Caption         =   "by Departure Date"
         Height          =   195
         Index           =   1
         Left            =   480
         TabIndex        =   13
         Top             =   360
         Width           =   1695
      End
      Begin VB.OptionButton Opt 
         Caption         =   "by Res #"
         Height          =   195
         Index           =   0
         Left            =   480
         TabIndex        =   14
         Top             =   720
         Width           =   1335
      End
      Begin VB.TextBox txt 
         Height          =   255
         Index           =   0
         Left            =   3120
         TabIndex        =   16
         Top             =   600
         Width           =   1575
      End
      Begin VB.Label lbl 
         Caption         =   "Reser&vation #:"
         Height          =   255
         Index           =   0
         Left            =   3360
         TabIndex        =   15
         Top             =   360
         Width           =   1095
      End
   End
   Begin VB.Frame fra 
      Caption         =   "Market Code"
      Height          =   1095
      Index           =   1
      Left            =   120
      TabIndex        =   17
      Top             =   1800
      Width           =   5415
      Begin VB.ListBox lstMrkt 
         Height          =   735
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   18
         Top             =   240
         Width           =   5175
      End
   End
   Begin VB.TextBox txtRptIdx 
      BackColor       =   &H0000FFFF&
      Height          =   375
      Left            =   3600
      TabIndex        =   37
      Text            =   "Text1"
      Top             =   0
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.TextBox txtRptName 
      BackColor       =   &H0000FFFF&
      Height          =   375
      Left            =   3240
      TabIndex        =   36
      Text            =   "Text1"
      Top             =   0
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.Frame fra 
      Caption         =   "Tour"
      Height          =   1095
      Index           =   4
      Left            =   120
      TabIndex        =   24
      Top             =   1800
      Width           =   5415
      Begin VB.ComboBox cmbTour 
         Height          =   315
         Left            =   1080
         TabIndex        =   26
         Top             =   240
         Width           =   3255
      End
      Begin VB.ComboBox cboDate 
         Height          =   315
         Left            =   1080
         Style           =   2  'Dropdown List
         TabIndex        =   28
         Top             =   600
         Width           =   3255
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Tour:"
         Height          =   255
         Index           =   1
         Left            =   480
         TabIndex        =   25
         Top             =   240
         Width           =   495
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Group:"
         Height          =   255
         Index           =   6
         Left            =   120
         TabIndex        =   27
         Top             =   600
         Width           =   855
      End
   End
   Begin VB.Frame fra 
      Caption         =   "Destination"
      Height          =   1095
      Index           =   2
      Left            =   120
      TabIndex        =   19
      Top             =   1800
      Width           =   5415
      Begin VB.ComboBox cmbCity 
         Height          =   315
         Left            =   2760
         Style           =   2  'Dropdown List
         TabIndex        =   23
         Top             =   480
         Width           =   2295
      End
      Begin VB.ComboBox cmbCountry 
         Height          =   315
         Left            =   240
         Style           =   2  'Dropdown List
         TabIndex        =   21
         Top             =   480
         Width           =   2295
      End
      Begin VB.Label lbl 
         Caption         =   "Ci&ty:"
         Height          =   255
         Index           =   3
         Left            =   2760
         TabIndex        =   22
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label lbl 
         Caption         =   "Countr&y:"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   20
         Top             =   240
         Width           =   855
      End
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   495
      Left            =   0
      ScaleHeight     =   495
      ScaleWidth      =   5625
      TabIndex        =   34
      Top             =   3555
      Width           =   5625
      Begin VB.CommandButton Cmd 
         Caption         =   "&Print Report"
         Height          =   375
         Index           =   1
         Left            =   1560
         TabIndex        =   33
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton Cmd 
         Caption         =   "&Close"
         Height          =   375
         Index           =   2
         Left            =   4200
         TabIndex        =   35
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton Cmd 
         Caption         =   "&View Report"
         Height          =   375
         Index           =   0
         Left            =   120
         TabIndex        =   32
         Top             =   0
         Width           =   1335
      End
   End
   Begin VB.Frame frameH 
      Caption         =   "Company"
      Height          =   855
      Index           =   0
      Left            =   120
      TabIndex        =   5
      Top             =   0
      Width           =   3855
      Begin VB.ComboBox cmbComp 
         Height          =   315
         Left            =   120
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   240
         Width           =   3015
      End
   End
   Begin VB.Frame frameH 
      Caption         =   "Res Status"
      Height          =   1815
      Index           =   2
      Left            =   4080
      TabIndex        =   0
      Top             =   0
      Width           =   1455
      Begin VB.CheckBox chkStat 
         Caption         =   "Cnx Option"
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   39
         Tag             =   "XU"
         Top             =   1440
         Width           =   1335
      End
      Begin VB.CheckBox chkStat 
         Caption         =   "Option"
         Height          =   255
         Index           =   4
         Left            =   120
         TabIndex        =   38
         Tag             =   "U"
         Top             =   1200
         Width           =   975
      End
      Begin VB.CheckBox chkStat 
         Caption         =   "On Request"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   1
         Tag             =   "R"
         Top             =   240
         Value           =   1  'Checked
         Width           =   1215
      End
      Begin VB.CheckBox chkStat 
         Caption         =   "Cancelled"
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   4
         Tag             =   "X"
         Top             =   960
         Value           =   1  'Checked
         Width           =   1095
      End
      Begin VB.CheckBox chkStat 
         Caption         =   "Operation"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   3
         Tag             =   "O"
         Top             =   720
         Value           =   1  'Checked
         Width           =   1095
      End
      Begin VB.CheckBox chkStat 
         Caption         =   "Confirmed"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   2
         Tag             =   "Q"
         Top             =   480
         Value           =   1  'Checked
         Width           =   1215
      End
   End
   Begin VB.Frame frameH 
      Caption         =   "Departure Dates"
      Height          =   855
      Index           =   1
      Left            =   120
      TabIndex        =   7
      Top             =   960
      Width           =   3855
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   270
         Index           =   0
         Left            =   600
         TabIndex        =   9
         Top             =   240
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   476
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   51314691
         CurrentDate     =   36937
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   270
         Index           =   1
         Left            =   2400
         TabIndex        =   11
         Top             =   240
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   476
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   51314691
         CurrentDate     =   36937
      End
      Begin VB.Label lbl 
         Caption         =   "T&o:"
         Height          =   255
         Index           =   5
         Left            =   2040
         TabIndex        =   10
         Top             =   240
         Width           =   255
      End
      Begin VB.Label lbl 
         Caption         =   "Fro&m:"
         Height          =   255
         Index           =   4
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Width           =   495
      End
   End
   Begin VB.Frame fra 
      Caption         =   "Customer / Supplier"
      Height          =   735
      Index           =   3
      Left            =   120
      TabIndex        =   29
      Top             =   1920
      Width           =   5415
      Begin VB.CommandButton cmdCust_Supp 
         Caption         =   "F&ind"
         Height          =   375
         Left            =   120
         TabIndex        =   30
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label lblCust_Supp 
         Alignment       =   2  'Center
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   390
         Left            =   1320
         TabIndex        =   31
         Top             =   240
         Width           =   3975
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Run Report"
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
Attribute VB_Name = "frmProfitLossRpt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private ind As Integer

Private Sub cmbCountry_Click()
    Dim txtSQL$
    txtSQL$ = "SELECT city_id, city_name FROM city WHERE country_id =" & cmbCountry.ItemData(cmbCountry.ListIndex) & " ORDER BY city_name"
    Call LoadBox_wText(cmbCity, txtSQL, 0, vALL)
End Sub
Private Sub cmbTour_Click()
    Dim txtSQL$
    txtSQL$ = "SELECT Distinct group_id, group_desc "
    txtSQL$ = txtSQL$ & "FROM tour WHERE tour_id = " & cmbTour.ItemData(cmbTour.ListIndex) & " AND group_id > 0 ORDER BY group_id"
    Call LoadBox(cboDate, txtSQL, 0)
End Sub
Private Sub cmbTour_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Or KeyAscii = 8 Then 'CR
        Call cmbTour_LostFocus
    End If
End Sub
Private Sub cmbTour_LostFocus()
    Dim txtSQL$
    If cmbTour.ListIndex < 0 Then
        If Len(Trim$(cmbTour.Text)) > 0 Then
            If IsNumeric(cmbTour.Text) Then
                txtSQL$ = "SELECT DISTINCT tour_id, CONVERT(varchar(5), tour_id) + ' - ' + description FROM tour WHERE tour_id = " & cmbTour.Text
            Else
                txtSQL$ = "SELECT DISTINCT tour_id, CONVERT(varchar(5), tour_id) + ' - ' + description FROM tour WHERE description LIKE '" & FixQuote(cmbTour.Text) & "%'"
            End If
            Call LoadBox(cmbTour, txtSQL$, 0)
        End If
    End If
End Sub
Private Sub cmd_Click(Index As Integer)
    flemnu_Click (Index)
End Sub
Private Sub cmdCust_Supp_Click()
    Dim txtSQL$
    Dim s_id As String

    lblCust_Supp.Caption = ""
    LoadVBForm frmFindRef
    gCHANGE = False
    frmFindRef.Show vbModal
    If gCHANGE = True Then
        If frmFindRef.optRef(0).Value = True Then   'Customer
            If Val(frmFindRef.Tag) > 0 Then
                txtSQL$ = "SELECT customer_id,name FROM customer "
                txtSQL$ = txtSQL$ & " WHERE customer_id = " & Val(frmFindRef.Tag)
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    cmdCust_Supp.Tag = "C"
                    lblCust_Supp.Visible = True
                    lblCust_Supp.Caption = Format(RECSET(0)("name"))
                    lblCust_Supp.Tag = RECSET(0)("customer_id")
                End If
                cmdCust_Supp.Tag = "C"
            End If
        Else    'Supplier
            If Val(frmFindRef.Tag) > 0 Then
                txtSQL$ = "Select supplier_id, name FROM supplier "
                txtSQL$ = txtSQL$ & " WHERE supplier_id= " & Val(frmFindRef.Tag)
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    lblCust_Supp.Visible = True
                    cmdCust_Supp.Tag = "S"
                    lblCust_Supp.Caption = Format(RECSET(0)("name"))
                    lblCust_Supp.Tag = RECSET(0)("supplier_id")
                End If
                cmdCust_Supp.Tag = "S"
            End If
        End If
        Unload frmFindRef
        Set frmFindRef = Nothing
   End If
End Sub
Private Sub flemnu_Click(Index As Integer)
    
    Dim stDate As String
    Dim endDate As String
    Dim frmTxt$, stat$, headStat$, Ref$
    Dim i As Long
    Dim s As String
    Dim s1 As String
    Dim comp As String
    Dim mrkt As String
    Dim sCntry As String
    Dim parMrkt As String
    Dim flag As Integer
    Dim iCounter As Integer
    Dim frmGrpTxt$
    Dim sort() As String
    Dim rptName As String
    Dim rptTitle As String
    Dim param() As String
    Dim subfrmTxt() As String

    frmTxt$ = ""
    stDate = ""
    endDate = ""
    rptTitle = Me.Caption
    rptName = gRPTDIR & Me.txtRptName
    
    Select Case Index
    Case 0, 1: 'view and print report
        'convert date formats to crystal rpts date format
        stDate = "Date(" & Year(dtPick(0).Value) & ", " & Month(dtPick(0).Value) & ", " & day(dtPick(0).Value) & ")"
        endDate = "Date(" & Year(dtPick(1).Value) & ", " & Month(dtPick(1).Value) & ", " & day(dtPick(1).Value) & ")"
       
        If cmdCust_Supp.Tag = "C" Then
            Ref$ = "{trip_header.customer_id}= " & lblCust_Supp.Tag & ""
        End If
        
        stat$ = ""
        headStat$ = ""
        For i = 0 To 5
            If chkStat(i).Value = vbChecked Then
                If stat$ = "" Then
                    stat$ = chkStat(i).Tag
                Else
                    stat$ = stat$ & ", " & chkStat(i).Tag
                End If
            End If
        Next i
        headStat$ = stat$
        stat$ = "{trip_header.status1} IN (""" & stat$ & """)"
        
        Select Case Me.txtRptIdx
        Case 0, 4:    'By reservation
            If opt(0).Value = True Then
                If dtPick(0).Value <> "" Then
                    frmTxt$ = "{trip_header.trip_id} = " & Trim$(txt(0).Text)
                Else
                    MsgBox "Please enter Reservation #", vbOKOnly, GetAppTitle
                    dtPick(0).SetFocus
                    Exit Sub
                End If
            Else
                If stDate = "" Or endDate = "" Then
                    MsgBox "Please check Departure Date Range", vbOKOnly, GetAppTitle
                    dtPick(1).SetFocus
                    Exit Sub
                Else
                    frmTxt$ = "{trip_header.start_date} in " & stDate & " to " & endDate
                End If
            End If
            ReDim param(5)
            param(1) = Trim$(cmbComp.Text)
            param(2) = Format(dtPick(0).Value, gDateFmt)
            param(3) = Format(dtPick(1).Value, gDateFmt)
            param(4) = Trim$(txt(0).Text)
            param(5) = Trim$(headStat$)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
        
        Case 1, 5:      'By Market
            If lstMrkt.Selected(0) <> True Then
                'set market string
                For i = 0 To lstMrkt.ListCount - 1
                    If lstMrkt.Selected(i) = True Then
                        s = lstMrkt.ItemData(i)
                        s1 = lstMrkt.List(i)
                        If flag = 0 Then
                            iCounter = 0
                            mrkt = s
                            parMrkt = s1
                            flag = 1
                        Else
                            mrkt = mrkt & ", " & s
                            parMrkt = parMrkt & ", " & s1
                            iCounter = iCounter + 1
                        End If
                    End If
                Next i
                If flag = 0 Then
                    Call MsgBox("At least one market field must be checked.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
                frmTxt$ = "{trip_header.market_code}IN [" & mrkt & "]"
            End If
            If stDate = "" Or endDate = "" Then
                MsgBox "Please check Departure Date Range", vbOKOnly, GetAppTitle
                Exit Sub
            Else
                If frmTxt$ = "" Then
                    frmTxt$ = frmTxt$ & "{trip_header.start_date} in " & stDate & " to " & endDate
                Else
                    frmTxt$ = frmTxt$ & " AND {trip_header.start_date} in " & stDate & " to " & endDate
                End If
            End If
            ReDim param(5)
            param(1) = Trim$(cmbComp.Text)
            param(2) = Format(dtPick(0).Value, gDateFmt)
            param(3) = Format(dtPick(1).Value, gDateFmt)
            param(4) = parMrkt
            param(5) = Trim$(headStat$)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
        
        Case 2:         'By destination
            If stDate <> "" Then
                    If endDate <> "" Then
                        frmTxt$ = "{trip_header.start_date} in " & stDate & " to " & endDate
                    Else
                        MsgBox "Please enter the date", vbOKOnly
                        dtPick(0).SetFocus
                        Exit Sub
                    End If
                Else
                    MsgBox "Please enter the date", vbOKOnly
                    dtPick(0).SetFocus
                    Exit Sub
                End If

            If cmbCountry.ListIndex > 0 Then
                frmTxt$ = frmTxt$ & " AND {country.country_id}=" & cmbCountry.ItemData(cmbCountry.ListIndex)
                If cmbCity.ListIndex > 0 Then
                    frmTxt$ = frmTxt$ & " AND {city.city_id}=" & cmbCity.ItemData(cmbCity.ListIndex)
                End If
            End If
            ReDim param(6)
            param(1) = Trim$(cmbComp.Text)
            param(2) = Format(dtPick(0).Value, gDateFmt)
            param(3) = Format(dtPick(1).Value, gDateFmt)
            param(4) = Trim$(cmbCountry.Text)
            param(5) = Trim$(cmbCity.Text)
            param(6) = Trim$(headStat$)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
        
        Case 3: 'PNL by tour
            If Len(cmbTour.Text) > 0 Then
                frmTxt$ = "{tour_view.tour_id} = " & mId(cmbTour.Text, 1, InStr(1, cmbTour.Text, "-") - 1) & " AND {tour_view.group_id} = " & cboDate.ItemData(cboDate.ListIndex) & ""
            Else
                MsgBox "Please enter a tour information", vbOKOnly, GetAppTitle
                cmbTour.SetFocus
                Exit Sub
            End If

            ReDim param(2)
            param(1) = Trim$(cmbTour.Text)
            param(2) = Trim$(cboDate.Text)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
            Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
            Exit Sub
        End Select
        
        If frmTxt$ <> "" Then
            If stat$ <> "" Then
                frmTxt$ = frmTxt$ & " AND " & stat$
            End If
        Else
            If stat$ <> "" Then
                frmTxt$ = " & stat$"
            End If
        End If
        
        If Ref$ <> "" Then
            frmTxt$ = frmTxt$ & " AND " & Ref$
        End If
        
        frmTxt$ = frmTxt$ & " AND {trip_header.company_code} = " & cmbComp.ItemData(cmbComp.ListIndex)
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
        Exit Sub
            
    Case 2: 'exit
        Unload Me
        
    End Select
    
End Sub
Private Sub Form_Initialize()
    SetFrames
End Sub
Private Sub Form_Load()

    Dim i As Integer
    Dim txtSQL$
    
    'load boxes
    txtSQL$ = "SELECT company_code, company_name FROM company ORDER by company_code"
    Call LoadBox(cmbComp, txtSQL, 0)
    If Val(gCoID) > 0 Then
        Call ChooseItem(cmbComp, CInt(gCoID))
    End If
    txtSQL$ = "SELECT id, description FROM lookup WHERE id >0 AND type='MARKETING CODE'"
    Call LoadBox_wText(lstMrkt, txtSQL, 0, vALL)
    
    txtSQL$ = "SELECT country_id, country_name FROM country ORDER BY country_name"
    Call LoadBox_wText(cmbCountry, txtSQL, 0, vALL)
    
    opt(1).Value = True
    txt(0).Visible = False
    lbl(0).Visible = False
    
    dtPick(0).Value = Now
    dtPick(1).Value = Now
    
    For i = Me.Fra.LBound + 1 To Me.Fra.UBound
        Me.Fra(i).Top = Me.Fra(0).Top
        Me.Fra(i).width = Me.Fra(0).width
        Me.Fra(i).height = Me.Fra(0).height
        Me.Fra(i).Left = Me.Fra(0).Left
    Next i
    
    SetFrames
    
End Sub
Private Sub SetFrames()

    Dim i   As Integer
    For i = Me.Fra.LBound To Me.Fra.UBound
        Me.Fra(i).Visible = False
    Next i

    Select Case Me.txtRptIdx
        Case 0, 4: 'by reser#
            Fra(0).Visible = True
        Case 1, 5: 'by market
            Fra(1).Visible = True
        Case 2: 'by destination
            Fra(2).Visible = True
        Case 3: 'by tour
            Fra(4).Visible = True
    End Select

End Sub
Private Sub lstMrkt_Click()
Dim i As Integer
    If lstMrkt.ListIndex = 0 Then
        For i = 1 To lstMrkt.ListCount - 1
            lstMrkt.Selected(i) = False
        Next i
    Else
        lstMrkt.Selected(0) = False
    End If

End Sub
Private Sub opt_Click(Index As Integer)
    Select Case Index
    Case 0: 'by res#
        lbl(0).Visible = True
        txt(0).Visible = True
        txt(0).Text = ""
    Case 1: 'by date
        lbl(0).Visible = False
        txt(0).Visible = False
        cmdCust_Supp.enabled = True
        lblCust_Supp.enabled = True
    End Select
End Sub
Private Sub txt_Change(Index As Integer)
    cmd(0).enabled = True
End Sub
Private Sub txtRptIdx_Change()
    SetFrames
End Sub
