VERSION 5.00
Begin VB.Form frmPckgExprt 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Export Tools"
   ClientHeight    =   5040
   ClientLeft      =   2985
   ClientTop       =   1980
   ClientWidth     =   7515
   ClipControls    =   0   'False
   ForeColor       =   &H80000008&
   Icon            =   "frmPckgExprt.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   5040
   ScaleWidth      =   7515
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Tag             =   "Company"
   Begin VB.ComboBox cmbSelcur 
      Height          =   315
      Left            =   5280
      Style           =   2  'Dropdown List
      TabIndex        =   23
      Top             =   2520
      Width           =   2055
   End
   Begin VB.CheckBox chkItin 
      Caption         =   "Include Itinerary.  The itinerary used for exporting is the first package selected."
      Height          =   495
      Left            =   4200
      TabIndex        =   22
      Top             =   240
      Width           =   3255
   End
   Begin VB.Frame Frame1 
      Caption         =   "Select Price Plans/Guest Configurations to Export"
      Height          =   1575
      Left            =   120
      TabIndex        =   9
      Top             =   2760
      Width           =   3735
      Begin VB.CheckBox chkGuest 
         Caption         =   "Land Only (Twin)"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   11
         Top             =   480
         Value           =   1  'Checked
         Width           =   1695
      End
      Begin VB.CheckBox chkGuest 
         Caption         =   "Triple (2 ADL, 1CHD)"
         Height          =   255
         Index           =   3
         Left            =   240
         TabIndex        =   13
         Top             =   960
         Value           =   1  'Checked
         Width           =   1935
      End
      Begin VB.CheckBox chkGuest 
         Caption         =   "Triple (3 ADL)"
         Height          =   255
         Index           =   4
         Left            =   240
         TabIndex        =   14
         Top             =   1200
         Value           =   1  'Checked
         Width           =   1455
      End
      Begin VB.CheckBox chkGuest 
         Caption         =   "Single"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   12
         Top             =   720
         Value           =   1  'Checked
         Width           =   1215
      End
      Begin VB.CheckBox chkGuest 
         Caption         =   "Twin"
         Enabled         =   0   'False
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   10
         Top             =   240
         Value           =   2  'Grayed
         Width           =   1095
      End
   End
   Begin VB.CommandButton btnMove 
      Caption         =   "<"
      Height          =   315
      Index           =   1
      Left            =   3570
      TabIndex        =   6
      Top             =   1920
      Width           =   375
   End
   Begin VB.CommandButton btnMove 
      Caption         =   ">"
      Height          =   315
      Index           =   0
      Left            =   3570
      TabIndex        =   5
      Top             =   1440
      Width           =   375
   End
   Begin VB.ListBox lstAll 
      Height          =   1230
      Left            =   4080
      MultiSelect     =   2  'Extended
      TabIndex        =   8
      Top             =   1080
      Width           =   3255
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   0
      ScaleHeight     =   615
      ScaleWidth      =   7515
      TabIndex        =   21
      Top             =   4425
      Width           =   7515
      Begin VB.CommandButton btnsel 
         Caption         =   "&Close"
         Height          =   375
         Index           =   4
         Left            =   6000
         Style           =   1  'Graphical
         TabIndex        =   20
         Top             =   120
         Width           =   1215
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "&Export"
         Height          =   375
         Index           =   2
         Left            =   4680
         Style           =   1  'Graphical
         TabIndex        =   19
         Top             =   120
         Width           =   1215
      End
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Fi&nd"
      Height          =   375
      Index           =   0
      Left            =   2880
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   480
      Width           =   855
   End
   Begin VB.TextBox txtItem 
      Height          =   255
      Index           =   2
      Left            =   120
      MaxLength       =   50
      TabIndex        =   1
      Top             =   480
      Width           =   2655
   End
   Begin VB.TextBox txtItem 
      Height          =   255
      Index           =   1
      Left            =   4080
      MaxLength       =   10
      TabIndex        =   18
      Top             =   3720
      Width           =   1935
   End
   Begin VB.TextBox txtItem 
      Height          =   255
      Index           =   0
      Left            =   4080
      MaxLength       =   50
      TabIndex        =   16
      Top             =   3120
      Width           =   3255
   End
   Begin VB.ListBox lstPckg 
      Height          =   1620
      Left            =   120
      MultiSelect     =   2  'Extended
      TabIndex        =   4
      Top             =   1080
      Width           =   3375
   End
   Begin VB.Label Label1 
      Caption         =   "Selling Currency:"
      Height          =   255
      Left            =   4080
      TabIndex        =   24
      Top             =   2520
      Width           =   1215
   End
   Begin VB.Label lbl 
      Caption         =   "Packages Selected for Export:"
      Height          =   255
      Index           =   1
      Left            =   4080
      TabIndex        =   7
      Top             =   840
      Width           =   2775
   End
   Begin VB.Label lbl 
      Caption         =   "Enter a Package # or Description:"
      Height          =   255
      Index           =   4
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   2535
   End
   Begin VB.Label lbl 
      Caption         =   "File &Name:"
      Height          =   255
      Index           =   3
      Left            =   4080
      TabIndex        =   17
      Top             =   3480
      Width           =   975
   End
   Begin VB.Label lbl 
      Caption         =   "Document &Title:"
      Height          =   255
      Index           =   2
      Left            =   4080
      TabIndex        =   15
      Top             =   2880
      Width           =   1455
   End
   Begin VB.Label lbl 
      Caption         =   "List of Packages:"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   3
      Top             =   840
      Width           =   1815
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Find"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Export to HTML"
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
Attribute VB_Name = "frmPckgExprt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Integer

Private Sub ExportHTML()
Dim i As Integer
Dim j As Integer
Dim k As Integer
Dim m As Integer
Dim txtSQL$, iLoc$
Dim txtSELECT$, txtFROM$, txtWhere$
Dim rval$, x&
Dim Name$, room$, Code$, dateStr$
Dim price() As Single
Dim begDate As Date
Dim endDate As Date
Dim newRow As Boolean
Dim dRange As Boolean
Dim FirstDate As Boolean

    
    i = FreeFile
    Open GetAppName() & gWEBDIR & txtItem(1).Text & ".htm" For Output As #i
    Print #i, "<html>"
    Print #i, "<head>"
    Print #i, "<title>" & txtItem(0).Text & "</title>"
    Print #i, "</head>"
    Print #i, "<body>"
    
    If chkItin.Value = 1 Then
        Print #i, "<p>Itinerary for " & txtItem(0).Text & "</p>" & vbCr & vbLf
        txtSQL$ = "SELECT DISTINCT detail_day, itinerary_id FROM package_detail WHERE package_id = " & lstAll.ItemData(0) & " ORDER BY detail_day"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Do Until RECSET(0).EOF
                txtSQL$ = "SELECT city_name, description FROM itinerary_view WHERE itinerary_id = '" & RECSET(0)("itinerary_id") & "' AND trip_id = 0"
                If ATTEMPT(1, QUERY, txtSQL, True) > 0 Then
                    Print #i, "<p><b>Day " & RECSET(0)("detail_day") & "</b><br>" & vbCr & vbLf & RECSET(1)("description") & ": <b>" & RECSET(1)("city_name") & "</b></p>"
                End If
                RECSET(0).MoveNext
            Loop
        End If
    End If
    
    Print #i, "<table border=1 cellspacing=0>"
    Print #i, "<tr>"
    Print #i, "<th>" & lstAll.List(0) & "</th>"
    Print #i, "<th>Twin<br>P.P.</th>"
    
    For j = 0 To lstAll.ListCount - 1
        txtSQL$ = "SELECT start_date, end_date FROM package_price WHERE package_id = " & lstAll.ItemData(j) & " AND price_config_id = 0 ORDER BY start_date"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            If RECSET(0)("start_date") <> RECSET(0)("end_date") Then    'Date Ranges
                dRange = True
            Else
                dRange = False
            End If
            
            txtSELECT$ = "SELECT DISTINCT package_price.start_date, package_price.end_date, package_price.price_desc AS desc0, package_price.price + package_price.air_price AS price0"
            txtFROM$ = " FROM package_price"
            txtWhere$ = " WHERE package_price.package_id = " & lstAll.ItemData(j) & " AND package_price.guest_config_id = 1  AND package_price.sale_curr = '" & Split(cmbSelcur.Text, "-")(0) & "'" 'AND package_price.start_date >= '" & RECSET(0)("start_date") & "' AND package_price.end_date <= '" & RECSET(0)("end_date") & "'"
            
            k = 0
            If chkGuest(1).Value > 0 Then
                k = k + 1
                txtSELECT$ = txtSELECT$ & ", package_price" & k & ".price_desc AS desc" & k & ", package_price" & k & ".price AS price" & k
                txtFROM$ = txtFROM$ & ", package_price AS package_price" & k
                txtWhere$ = txtWhere$ & " AND (package_price.package_id = package_price" & k & ".package_id AND package_price.start_date = package_price" & k & ".start_date AND package_price" & k & ".guest_config_id = 1 AND package_price" & k & ".pax_type = 1)"
                If j = 0 Then
                    Print #i, "<th>Land Only<br>Twin P.P.</th>"
                End If
            End If
            If chkGuest(2).Value > 0 Then
                k = k + 1
                txtSELECT$ = txtSELECT$ & ", package_price" & k & ".price_desc AS desc" & k & ", package_price" & k & ".price + package_price" & k & ".air_price AS price" & k
                txtFROM$ = txtFROM$ & ", package_price AS package_price" & k
                txtWhere$ = txtWhere$ & " AND (package_price.package_id = package_price" & k & ".package_id AND package_price.start_date = package_price" & k & ".start_date AND package_price" & k & ".guest_config_id = 2 AND package_price" & k & ".pax_type = 1)"
                If j = 0 Then
                    Print #i, "<th>Single<br>Supp.</th>"
                End If
            End If
            If chkGuest(3).Value > 0 Then
                k = k + 1
                txtSELECT$ = txtSELECT$ & ", package_price" & k & ".price_desc AS desc" & k & ", package_price" & k & ".price + package_price" & k & ".air_price AS price" & k
                txtFROM$ = txtFROM$ & ", package_price AS package_price" & k
                txtWhere$ = txtWhere$ & " AND (package_price.package_id = package_price" & k & ".package_id AND package_price.start_date = package_price" & k & ".start_date AND package_price" & k & ".guest_config_id = 5 AND package_price" & k & ".pax_type = 4)"
                If j = 0 Then
                    Print #i, "<th>3rd Child<br>under 12</th>"
                End If
            End If
            If chkGuest(4).Value > 0 Then
                k = k + 1
                txtSELECT$ = txtSELECT$ & ", package_price" & k & ".price_desc AS desc" & k & ", package_price" & k & ".price + package_price" & k & ".air_price AS price" & k
                txtFROM$ = txtFROM$ & ", package_price AS package_price" & k
                txtWhere$ = txtWhere$ & " AND (package_price.package_id = package_price" & k & ".package_id AND package_price.start_date = package_price" & k & ".start_date AND package_price" & k & ".guest_config_id = 3 AND package_price" & k & ".pax_type = 3)"
                If j = 0 Then
                    Print #i, "<th>3rd<br>Adult</th>"
                End If
            End If
            If j = 0 Then
                Print #i, "</tr>"
            End If
            txtSQL$ = txtSELECT$ & txtFROM$ & txtWhere$ & " ORDER BY price0, package_price.start_date"
            If ATTEMPT(2, QUERY, txtSQL, True) > 0 Then
                If j > 0 Then
                    Print #i, "<tr>"
                    Print #i, "<th colspan=" & k & " align=left>" & lstAll.List(j) & "</th>"
                    Print #i, "</tr>"
                End If
                
                ReDim price(k)
                For m = 0 To k
                    price(m) = RECSET(2)("price" & m)
                Next m
                dateStr$ = ""
                newRow = False
                'BegDate = RECSET(2)("start_date")
                'enddate = RECSET(2)("end_date")
                
                Do Until RECSET(2).EOF
                    For m = 0 To k
                        If price(m) <> RECSET(2)("price" & m) Then
                            newRow = True
                            Exit For
                        End If
                    Next m
                    If newRow Then
                        Print #i, "<tr>"
                        Print #i, "<td>" & dateStr$ & "</td>"
                        Print #i, "<td align=right>" & Format(price(0), "0") & "</td>"

                        For m = 1 To k
                            If m = 1 And chkGuest(1).Value = 1 Then
                                Print #i, "<td align=right>" & Format(price(1), "0;-0") & "</td>"
                            Else
                                If (price(m) - price(0)) < 0 Then
                                    Print #i, "<td align=right>(" & Format(price(m) - price(0), "0;-0") & ")</td>"
                                Else
                                    Print #i, "<td align=right>" & Format(price(m) - price(0), "0;-0") & "</td>"
                                End If
                            End If
                        Next m
                        Print #i, "</tr>"
                        dateStr$ = ""
                        newRow = False
                    End If
                    
                    If dRange Then
                        If Len(dateStr$) > 0 Then
                            If Year(begDate) <> Year(RECSET(2)("start_date")) Then
                                dateStr$ = dateStr$ & ", " & Format(RECSET(2)("start_date"), "mmm d") & "-" & Format(RECSET(2)("end_date"), "mmm d 'yy")
                            Else
                                dateStr$ = dateStr$ & ", " & Format(RECSET(2)("start_date"), "mmm d") & "-" & Format(RECSET(2)("end_date"), "mmm d")
                            End If
                        Else
'                            If Year(BegDate) <> Year(RECSET(2)("start_date")) Then
                                dateStr$ = Format(RECSET(2)("start_date"), "mmm d") & "-" & Format(RECSET(2)("end_date"), "mmm d 'yy")
'                            Else
'                                dateStr$ = Format(RECSET(2)("start_date"), "mmm d") & "-" & Format(RECSET(2)("end_date"), "mmm d")
'                            End If
                        End If
                    Else
                        If Len(dateStr$) > 0 Then
                            If Year(begDate) <> Year(RECSET(2)("start_date")) Then
                                dateStr$ = dateStr$ & ", " & Format(RECSET(2)("start_date"), "mmm d 'yy")
                            ElseIf Month(begDate) <> Month(RECSET(2)("start_date")) Then
                                dateStr$ = dateStr$ & "; " & Format(RECSET(2)("start_date"), "mmm d")
                            Else
                                dateStr$ = dateStr$ & ", " & Format(RECSET(2)("start_date"), "d")
                            End If
                        Else
                            If Year(begDate) <> Year(RECSET(2)("start_date")) Then
                                dateStr$ = Format(RECSET(2)("start_date"), "mmm d 'yy")
                            Else
                                dateStr$ = Format(RECSET(2)("start_date"), "mmm d")
                            End If
                        End If
                    End If

                    begDate = RECSET(2)("start_date")
                    endDate = RECSET(2)("end_date")
                    For m = 0 To k
                        price(m) = RECSET(2)("price" & m)
                    Next m
                    RECSET(2).MoveNext
                Loop

                'Print last record
                Print #i, "<tr>"
                Print #i, "<td>" & dateStr$ & "</td>"
                Print #i, "<td align=right>" & Format(price(0), "0") & "</td>"

                For m = 1 To k
                    If m = 1 And chkGuest(1).Value = 1 Then
                        Print #i, "<td align=right>" & Format(price(1), "0;-0") & "</td>"
                    Else
                        If (price(m) - price(0)) < 0 Then
                            Print #i, "<td align=right>(" & Format(price(m) - price(0), "0;-0") & ")</td>"
                        Else
                            Print #i, "<td align=right>" & Format(price(m) - price(0), "0;-0") & "</td>"
                        End If
                    End If
                Next m
                Print #i, "</tr>"
                dateStr$ = ""
            Else
                MsgBox "Not all of the Price Plans for Package " & lstAll.List(i) & " exists.  This Package will be excluded from the Document.  Please select only existing Price Plans for Exporting.", vbOKOnly, GetAppTitle
            End If
        End If
    Next j
    Print #i, "</table>"
    
    Print #i, "</body>"
    Print #i, "</html>"
    Close i
    
    iLoc$ = GetAppName() & gWEBDIR & txtItem(1).Text & ".htm"
    
    'get exe name; strip off null at end; add internet address; execute
    rval$ = Space$(128)
    x& = FindExecutable(GetAppName() & gWEBDIR & "index.htm", "", rval$)
    rval$ = Left$(rval$, InStr(1, rval$, Chr$(0), 1) - 1)
    
    'check win version
    If Left$(GetWinVer(), 3) Like "3.1*" Then   '3.1 or 3.11
        x& = WinExec(rval$ & " " & iLoc$, 3)   'max w/focus
    Else
        x& = WinExec("""" & rval$ & """ " & iLoc$, 3)   'max w/focus
    End If

    If x& > 32 Then
        'Call MsgBox("Export Complete.", vbExclamation, getapptitle)
    ElseIf x& = 16 Then
        Call MsgBox("Your WEB Browser Software is already running.  Only one copy at a time may be executed.", vbExclamation, GetAppTitle)
    Else
        Call MsgBox("Unable to launch WEB Browser Software.  Be sure a Browser Program is installed and registered with Windows.", vbExclamation, GetAppTitle)
    End If
    
End Sub
Private Sub btnMove_Click(Index As Integer)
Dim i As Integer

    Select Case Index
    Case 0:     'Move to right
        For i = 0 To lstPckg.ListCount - 1
            If lstPckg.Selected(i) = True Then
                lstAll.AddItem lstPckg.List(i)
                lstAll.ItemData(lstAll.NewIndex) = lstPckg.ItemData(i)
            End If
        Next i
        For i = 0 To lstPckg.ListCount - 1
            If i > lstPckg.ListCount - 1 Then Exit For
            If lstPckg.Selected(i) = True Then
                lstPckg.RemoveItem (i)
                i = i - 1
            End If
        Next i
        
    Case 1:     'Move to left
        For i = 0 To lstAll.ListCount - 1
            If lstAll.Selected(i) = True Then
                lstPckg.AddItem lstAll.List(i)
                lstPckg.ItemData(lstPckg.NewIndex) = lstAll.ItemData(i)
            End If
        Next i
        For i = 0 To lstAll.ListCount - 1
            If i > lstAll.ListCount - 1 Then Exit For
            If lstAll.Selected(i) = True Then
                lstAll.RemoveItem (i)
                i = i - 1
            End If
        Next i
        
    End Select
    
    If lstAll.ListCount > 0 Then
        btnsel(2).enabled = True
        flemnu(2).enabled = True
    Else
        btnsel(2).enabled = False
        flemnu(2).enabled = False
    End If
    
End Sub

Private Sub btnsel_Click(Index As Integer)

    flemnu_Click (Index)
    
End Sub


Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$
Dim i As Integer
    Select Case Index
    Case 0:     'Find
        If IsNumeric(txtItem(2).Text) Then
            txtSQL$ = "SELECT package_id, pckg_description + ' (#' + CONVERT(varchar(10), package_id) + ')', pckg_description FROM package_header WHERE package_id = " & Format(txtItem(2).Text)
        Else
            txtSQL$ = "SELECT package_id, pckg_description + ' (#' + CONVERT(varchar(10), package_id) + ')', pckg_description FROM package_header WHERE pckg_description LIKE '%" & FixQuote(txtItem(2).Text) & "%' ORDER BY pckg_description"
        End If
        Call LoadBox(lstPckg, txtSQL$, 0)

    Case 1:     'Dash
    
    Case 2:     'Export
        If lstAll.ListCount <= 0 Then Exit Sub
        
        For i = 0 To 1
            If Len(Trim$(txtItem(i).Text)) <= 0 Then
                Call MsgBox("Please enter a Title and File Name before Exporting.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        Next
        
        Call ExportHTML
        
    Case 3:
    
    Case 4:     'Close
        Unload Me
        
    End Select
    
End Sub

Private Sub Form_Load()
    Dim txtSQL$
    Call PlaceForm(Me)
    
    btnsel(2).enabled = False
    flemnu(2).enabled = False
    txtSQL$ = "SELECT DISTINCT 0, currency_code + ' - ' + description, currency_code FROM curr WHERE base_currency = '" & gCurr & "' AND currency_type = 2 ORDER BY currency_code"

    Call LoadBox(cmbSelcur, txtSQL$, 0)
    If cmbSelcur.ListCount > 0 Then
      Call ChooseText_wDash(cmbSelcur, gCurr)
    End If
End Sub

Private Sub lstAll_DblClick()

    Call btnMove_Click(1)
    
End Sub

Private Sub lstPckg_DblClick()

    Call btnMove_Click(0)
    
End Sub

Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)

    If Index = 2 Then
        If KeyAscii = 13 Then
            Call flemnu_Click(0)
        End If
    End If
    
End Sub

Private Sub ExportHTMLOld()
Dim i As Integer
Dim j As Integer
Dim k As Integer
Dim txtSQL$, iLoc$
Dim rval$, x&
Dim Name$, room$, Code$, dateStr$
Dim price As Single
Dim begDate As Date
Dim endDate As Date
    
    i = FreeFile
    Open GetAppName() & gWEBDIR & txtItem(1).Text & ".htm" For Output As #i
    Print #i, "<html>"
    Print #i, "<head>"
    Print #i, "<title>" & txtItem(0).Text & "</title>"
    Print #i, "</head>"
    Print #i, "<body>"
    
    If chkItin.Value = 1 Then
        Print #i, "<p>Itinerary for " & txtItem(0).Text & "</p>" & vbCr & vbLf
        txtSQL$ = "SELECT DISTINCT detail_day, itinerary_id FROM package_detail WHERE package_id = " & lstAll.ItemData(0) & " ORDER BY detail_day"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Do Until RECSET(0).EOF
                txtSQL$ = "SELECT city_name, description FROM itinerary_view WHERE itinerary_id = '" & RECSET(0)("itinerary_id") & "' AND trip_id = 0"
                If ATTEMPT(1, QUERY, txtSQL, True) > 0 Then
                    Print #i, "<p><b>Day " & RECSET(0)("detail_day") & "</b><br>" & vbCr & vbLf & RECSET(1)("description") & ": <b>" & RECSET(1)("city_name") & "</b></p>"
                End If
                RECSET(0).MoveNext
            Loop
        End If
    End If
    
    Print #i, "<table border=0 cellspacing=0>"
    Print #i, "<tr>"
    Print #i, "<th>" & txtItem(0).Text & "</th>"
    Print #i, "<th>Twin<br>P.P.</th>"
    Print #i, "<th>Land Only<br>Twin P.P.</th>"
    Print #i, "<th>Single<br>Supp.</th>"
    Print #i, "<th>3rd Child<br>under 12</th>"
    Print #i, "<th>3rd<br>Adult</th>"
    Print #i, "</tr>"
    
    For j = 0 To lstAll.ListCount - 1
        If i > 0 Then
            Print #i, "<tr>"
            Print #i, "<td colspan=5><hr></td>"
            Print #i, "</tr>"
        End If
        Print #i, "<tr>"
        Print #i, "<th colspan=5 align=left>" & lstAll.List(j) & "</th>"
        Print #i, "</tr>"
        
        txtSQL$ = "SELECT start_date, end_date FROM package_price WHERE package_id = " & lstAll.ItemData(j) & " AND price_config_id = 0"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            If RECSET(0)("start_date") <> RECSET(0)("end_date") Then    'Date Ranges
                txtSQL$ = "SELECT DISTINCT price + air_price AS price, MIN(start_date) AS min_start FROM package_price WHERE package_id = " & lstAll.ItemData(j) & " AND guest_config_id = 1 AND pax_type = 1 GROUP BY price, air_price ORDER BY MIN(start_date)"
                If ATTEMPT(2, QUERY, txtSQL, True) > 0 Then
                    Do Until RECSET(2).EOF
                        txtSQL$ = "SELECT DISTINCT start_date, end_date, price_desc, price + air_price AS price FROM package_price WHERE package_id = " & lstAll.ItemData(j) & " AND guest_config_id = 1 AND price + air_price = " & RECSET(2)("price") & " ORDER BY price, start_date"
                        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                            price = RECSET(0)("price")
                            dateStr$ = ""
                            Do Until RECSET(0).EOF
                                If RECSET(0)("price") <> price Then
                                    Print #i, "<tr>"
                                    Print #i, "<td>" & dateStr$ & "</td>"
                                    Print #i, "<td align=right>" & Format(price, "0") & "</td>"
                                    
                                    For k = 1 To 4      'Loop through guest_configs
                                        If chkGuest(k).Value > 0 Then
                                            If k = 1 Then
                                                txtSQL$ = "SELECT DISTINCT price FROM package_price WHERE package_id = " & lstAll.ItemData(j) & " AND guest_config_id = 1 AND pax_type = 1 AND start_date >= '" & RECSET(0)("start_date") & "' AND end_date <= '" & RECSET(0)("end_date") & "'"
                                            ElseIf k = 2 Then
                                                txtSQL$ = "SELECT DISTINCT price + air_price AS price FROM package_price WHERE package_id = " & lstAll.ItemData(j) & " AND guest_config_id = 2 AND pax_type = 1 AND start_date >= '" & RECSET(0)("start_date") & "' AND end_date <= '" & RECSET(0)("end_date") & "'"
                                            ElseIf k = 3 Then
                                                txtSQL$ = "SELECT DISTINCT price + air_price AS price FROM package_price WHERE package_id = " & lstAll.ItemData(j) & " AND guest_config_id = 5 AND pax_type = 4 AND start_date >= '" & RECSET(0)("start_date") & "' AND end_date <= '" & RECSET(0)("end_date") & "'"
                                            Else
                                                txtSQL$ = "SELECT DISTINCT price + air_price AS price FROM package_price WHERE package_id = " & lstAll.ItemData(j) & " AND guest_config_id = 3 AND pax_type = 3 AND start_date >= '" & RECSET(0)("start_date") & "' AND end_date <= '" & RECSET(0)("end_date") & "'"
                                            End If
                                            If ATTEMPT(1, QUERY, txtSQL, True) > 0 Then
                                                If k = 1 Then
                                                    Print #i, "<td align=right>" & Format(RECSET(1)("price"), "0;-0") & "</td>"
                                                Else
                                                    If (RECSET(1)("price") - RECSET(0)("price")) < 0 Then
                                                        Print #i, "<td align=right>(" & Format(RECSET(1)("price") - RECSET(0)("price"), "0;-0") & ")</td>"
                                                    Else
                                                        Print #i, "<td align=right>" & Format(RECSET(1)("price") - RECSET(0)("price"), "0;-0") & "</td>"
                                                    End If
                                                End If
                                            Else
                                                Print #i, "<td></td>"
                                            End If
                                        Else
                                            Print #i, "<td></td>"
                                        End If
                                    Next k
                                    Print #i, "</tr>"
                                    dateStr$ = ""
                                End If
                                
                                If Len(dateStr$) > 0 Then
                                    If Year(begDate) <> Year(RECSET(0)("start_date")) Then
                                        dateStr$ = dateStr$ & ", " & Format(RECSET(0)("start_date"), "mmm d") & "-" & Format(RECSET(0)("end_date"), "mmm d 'yy")
                                    Else
                                        dateStr$ = dateStr$ & ", " & Format(RECSET(0)("start_date"), "mmm d") & "-" & Format(RECSET(0)("end_date"), "mmm d")
                                    End If
                                Else
                                    If Year(begDate) <> Year(RECSET(0)("start_date")) Then
                                        dateStr$ = Format(RECSET(0)("start_date"), "mmm d") & "-" & Format(RECSET(0)("end_date"), "mmm d 'yy")
                                    Else
                                        dateStr$ = Format(RECSET(0)("start_date"), "mmm d") & "-" & Format(RECSET(0)("end_date"), "mmm d")
                                    End If
                                End If
                                
                                begDate = RECSET(0)("start_date")
                                endDate = RECSET(0)("end_date")
                                price = RECSET(0)("price")
                                RECSET(0).MoveNext
                            Loop
                            
                            'Print last record
                            Print #i, "<tr>"
                            Print #i, "<td>" & dateStr$ & "</td>"
                            Print #i, "<td align=right>" & Format(price, "0") & "</td>"
                            
                            For k = 1 To 4      'Loop through guest_configs
                                If chkGuest(k).Value > 0 Then
                                    If k = 1 Then
                                        txtSQL$ = "SELECT DISTINCT price FROM package_price WHERE package_id = " & lstAll.ItemData(j) & " AND guest_config_id = 1 AND pax_type = 1 AND start_date >= '" & begDate & "' AND end_date <= '" & endDate & "'"
                                    ElseIf k = 2 Then
                                        txtSQL$ = "SELECT DISTINCT price + air_price AS price FROM package_price WHERE package_id = " & lstAll.ItemData(j) & " AND guest_config_id = 2 AND pax_type = 1 AND start_date >= '" & begDate & "' AND end_date <= '" & endDate & "'"
                                    ElseIf k = 3 Then
                                        txtSQL$ = "SELECT DISTINCT price + air_price AS price FROM package_price WHERE package_id = " & lstAll.ItemData(j) & " AND guest_config_id = 5 AND pax_type = 4 AND start_date >= '" & begDate & "' AND end_date <= '" & endDate & "'"
                                    Else
                                        txtSQL$ = "SELECT DISTINCT price + air_price AS price FROM package_price WHERE package_id = " & lstAll.ItemData(j) & " AND guest_config_id = 3 AND pax_type = 3 AND start_date >= '" & begDate & "' AND end_date <= '" & endDate & "'"
                                    End If
                                    If ATTEMPT(1, QUERY, txtSQL, True) > 0 Then
                                        If k = 1 Then
                                            Print #i, "<td align=right>" & Format(RECSET(1)("price"), "0;-0") & "</td>"
                                        Else
                                            If (RECSET(1)("price") - price) < 0 Then
                                                Print #i, "<td align=right>(" & Format(RECSET(1)("price") - price, "0;-0") & ")</td>"
                                            Else
                                                Print #i, "<td align=right>" & Format(RECSET(1)("price") - price, "0;-0") & "</td>"
                                            End If
                                        End If
                                    Else
                                        Print #i, "<td></td>"
                                    End If
                                Else
                                    Print #i, "<td></td>"
                                End If
                            Next k
                            Print #i, "</tr>"
                            dateStr$ = ""
                        End If
                        RECSET(2).MoveNext
                    Loop
                End If
            Else            'Departure Dates
                txtSQL$ = "SELECT DISTINCT start_date, price_desc, price + air_price AS price FROM package_price WHERE package_id = " & lstAll.ItemData(j) & " AND guest_config_id = 1 ORDER BY start_date"
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    price = RECSET(0)("price")
                    dateStr$ = ""
                    Do Until RECSET(0).EOF
                        If RECSET(0)("price") <> price Then
                            Print #i, "<tr>"
                            Print #i, "<td>" & dateStr$ & "</td>"
                            Print #i, "<td align=right>" & Format(price, "0") & "</td>"
                            
                            For k = 1 To 4      'Loop through guest_configs
                                If chkGuest(k).Value > 0 Then
                                    If k = 1 Then
                                        txtSQL$ = "SELECT DISTINCT price FROM package_price WHERE package_id = " & lstAll.ItemData(j) & " AND guest_config_id = 1 AND pax_type = 1 AND start_date >= '" & begDate & "' AND end_date <= '" & begDate & "'"
                                    ElseIf k = 2 Then
                                        txtSQL$ = "SELECT DISTINCT price + air_price AS price FROM package_price WHERE package_id = " & lstAll.ItemData(j) & " AND guest_config_id = 2 AND pax_type = 1 AND start_date >= '" & begDate & "' AND end_date <= '" & begDate & "'"
                                    ElseIf k = 3 Then
                                        txtSQL$ = "SELECT DISTINCT price + air_price AS price FROM package_price WHERE package_id = " & lstAll.ItemData(j) & " AND guest_config_id = 5 AND pax_type = 4 AND start_date >= '" & begDate & "' AND end_date <= '" & begDate & "'"
                                    Else
                                        txtSQL$ = "SELECT DISTINCT price + air_price AS price FROM package_price WHERE package_id = " & lstAll.ItemData(j) & " AND guest_config_id = 3 AND pax_type = 3 AND start_date >= '" & begDate & "' AND end_date <= '" & begDate & "'"
                                    End If
                                    If ATTEMPT(1, QUERY, txtSQL, True) > 0 Then
                                        If k = 1 Then
                                            Print #i, "<td align=right>" & Format(RECSET(1)("price")) & "</td>"
                                        Else
                                            If (RECSET(1)("price") - price) < 0 Then
                                                Print #i, "<td align=right>(" & Format(RECSET(1)("price") - price) & ")</td>"
                                            Else
                                                Print #i, "<td align=right>" & Format(RECSET(1)("price") - price) & "</td>"
                                            End If
                                        End If
                                    Else
                                        Print #i, "<td></td>"
                                    End If
                                Else
                                    Print #i, "<td></td>"
                                End If
                            Next k
                            Print #i, "</tr>"
                            dateStr$ = ""
                        End If
                        
                        If Len(dateStr$) > 0 Then
                            If Year(begDate) <> Year(RECSET(0)("start_date")) Then
                                dateStr$ = dateStr$ & ", " & Format(RECSET(0)("start_date"), "mmm d 'yy")
                            ElseIf Month(begDate) <> Month(RECSET(0)("start_date")) Then
                                dateStr$ = dateStr$ & "; " & Format(RECSET(0)("start_date"), "mmm d")
                            Else
                                dateStr$ = dateStr$ & ", " & Format(RECSET(0)("start_date"), "d")
                            End If
                        Else
                            If Year(begDate) <> Year(RECSET(0)("start_date")) Then
                                dateStr$ = Format(RECSET(0)("start_date"), "mmm d 'yy")
                            Else
                                dateStr$ = Format(RECSET(0)("start_date"), "mmm d")
                            End If
                        End If
                        
                        begDate = RECSET(0)("start_date")
                        price = RECSET(0)("price")
                        RECSET(0).MoveNext
                    Loop
                    
                    'Print last record
                    Print #i, "<tr>"
                    Print #i, "<td>" & dateStr$ & "</td>"
                    Print #i, "<td align=right>" & Format(price, "0") & "</td>"
                    
                    For k = 1 To 4      'Loop through guest_configs
                        If chkGuest(k).Value > 0 Then
                            If k = 1 Then
                                txtSQL$ = "SELECT DISTINCT price FROM package_price WHERE package_id = " & lstAll.ItemData(j) & " AND guest_config_id = 1 AND pax_type = 1 AND start_date >= '" & begDate & "' AND end_date <= '" & begDate & "'"
                            ElseIf k = 2 Then
                                txtSQL$ = "SELECT DISTINCT price + air_price AS price FROM package_price WHERE package_id = " & lstAll.ItemData(j) & " AND guest_config_id = 2 AND pax_type = 1 AND start_date >= '" & begDate & "' AND end_date <= '" & begDate & "'"
                            ElseIf k = 3 Then
                                txtSQL$ = "SELECT DISTINCT price + air_price AS price FROM package_price WHERE package_id = " & lstAll.ItemData(j) & " AND guest_config_id = 5 AND pax_type = 4 AND start_date >= '" & begDate & "' AND end_date <= '" & begDate & "'"
                            Else
                                txtSQL$ = "SELECT DISTINCT price + air_price AS price FROM package_price WHERE package_id = " & lstAll.ItemData(j) & " AND guest_config_id = 3 AND pax_type = 3 AND start_date >= '" & begDate & "' AND end_date <= '" & begDate & "'"
                            End If
                            If ATTEMPT(1, QUERY, txtSQL, True) > 0 Then
                                If k = 1 Then
                                    Print #i, "<td align=right>" & Format(RECSET(1)("price"), "0;-0") & "</td>"
                                Else
                                    If (RECSET(1)("price") - price) < 0 Then
                                        Print #i, "<td align=right>(" & Format(RECSET(1)("price") - price, "0;-0") & ")</td>"
                                    Else
                                        Print #i, "<td align=right>" & Format(RECSET(1)("price") - price, "0;-0") & "</td>"
                                    End If
                                End If
                            Else
                                Print #i, "<td></td>"
                            End If
                        Else
                            Print #i, "<td></td>"
                        End If
                    Next k
                    Print #i, "</tr>"
                    dateStr$ = ""
                End If
            End If
        End If
    Next j
    Print #i, "</table>"
    
    Print #i, "</body>"
    Print #i, "</html>"
    Close i
    
    iLoc$ = GetAppName() & gWEBDIR & txtItem(1).Text & ".htm"
    
    'get exe name; strip off null at end; add internet address; execute
    rval$ = Space$(128)
    x& = FindExecutable(GetAppName() & gWEBDIR & "index.htm", "", rval$)
    rval$ = Left$(rval$, InStr(1, rval$, Chr$(0), 1) - 1)
    
    'check win version
    If Left$(GetWinVer(), 3) Like "3.1*" Then   '3.1 or 3.11
        x& = WinExec(rval$ & " " & iLoc$, 3)   'max w/focus
    Else
        x& = WinExec("""" & rval$ & """ " & iLoc$, 3)   'max w/focus
    End If

    If x& > 32 Then
        'Call MsgBox("Export Complete.", vbExclamation, getapptitle)
    ElseIf x& = 16 Then
        Call MsgBox("Your WEB Browser Software is already running.  Only one copy at a time may be executed.", vbExclamation, GetAppTitle)
    Else
        Call MsgBox("Unable to launch WEB Browser Software.  Be sure a Browser Program is installed and registered with Windows.", vbExclamation, GetAppTitle)
    End If
    
End Sub
