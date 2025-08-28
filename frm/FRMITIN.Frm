VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmItin 
   Caption         =   "Itineraries"
   ClientHeight    =   8865
   ClientLeft      =   915
   ClientTop       =   1065
   ClientWidth     =   14190
   ClipControls    =   0   'False
   ForeColor       =   &H80000008&
   Icon            =   "FRMITIN.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   8865
   ScaleWidth      =   14190
   Begin VB.TextBox txtCallingProgram 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   5280
      TabIndex        =   42
      Top             =   1200
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.TextBox txtLayoutItinerary 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   5160
      TabIndex        =   41
      Top             =   600
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.TextBox txtMode 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   5760
      TabIndex        =   40
      Text            =   "0"
      Top             =   240
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Frame fmeItineraryDetails 
      Caption         =   "Itinerary Details :"
      Height          =   8175
      Left            =   6480
      TabIndex        =   28
      Top             =   120
      Width           =   7695
      Begin VB.TextBox txtItineraryID 
         BackColor       =   &H0000FFFF&
         Height          =   255
         Left            =   6120
         MaxLength       =   10
         TabIndex        =   39
         Text            =   "0"
         Top             =   360
         Visible         =   0   'False
         Width           =   705
      End
      Begin VB.CommandButton cmdSpellCheck 
         Caption         =   "Check Spelling"
         Height          =   375
         Left            =   5280
         TabIndex        =   15
         Top             =   1440
         Width           =   1575
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "Save"
         Height          =   375
         Left            =   3120
         TabIndex        =   21
         Top             =   7680
         Width           =   1215
      End
      Begin VB.TextBox txtItineraryMaxMileage 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1680
         MaxLength       =   10
         TabIndex        =   17
         Text            =   "0"
         Top             =   6600
         Width           =   1425
      End
      Begin VB.TextBox txtItineraryTotalTime 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   5280
         MaxLength       =   10
         TabIndex        =   18
         Text            =   "0"
         Top             =   6600
         Width           =   1425
      End
      Begin VB.TextBox txtItineraryWebPage 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   19
         Top             =   6960
         Width           =   5025
      End
      Begin VB.TextBox txtItineraryRemarks 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   20
         Top             =   7320
         Width           =   5025
      End
      Begin VB.TextBox txtItineraryDescription 
         BackColor       =   &H00FFFFFF&
         Height          =   4635
         Left            =   120
         MaxLength       =   7000
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   16
         Tag             =   "description"
         Top             =   1920
         Width           =   7425
      End
      Begin VB.ComboBox cboItineraryCity 
         Height          =   315
         Left            =   1440
         TabIndex        =   12
         Top             =   720
         Width           =   4575
      End
      Begin VB.TextBox txtItinerary 
         Height          =   285
         Left            =   1440
         MaxLength       =   25
         TabIndex        =   11
         Top             =   360
         Width           =   3855
      End
      Begin VB.Frame fme 
         Caption         =   "Status :"
         Height          =   615
         Index           =   4
         Left            =   1440
         TabIndex        =   31
         Top             =   1080
         Width           =   2295
         Begin VB.OptionButton optItineraryStatus 
            Caption         =   "Open"
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   13
            Top             =   240
            Value           =   -1  'True
            Width           =   855
         End
         Begin VB.OptionButton optItineraryStatus 
            Caption         =   "Close"
            Height          =   255
            Index           =   1
            Left            =   1200
            TabIndex        =   14
            Top             =   240
            Width           =   855
         End
      End
      Begin VB.Label Label1 
         Caption         =   "Duration in Hours :"
         Height          =   255
         Index           =   9
         Left            =   3720
         TabIndex        =   38
         Top             =   6600
         Width           =   1455
      End
      Begin VB.Label Label1 
         Caption         =   "Remarks :"
         Height          =   255
         Index           =   8
         Left            =   720
         TabIndex        =   37
         Top             =   7320
         Width           =   855
      End
      Begin VB.Label Label1 
         Caption         =   "Web Page :"
         Height          =   255
         Index           =   7
         Left            =   600
         TabIndex        =   36
         Top             =   6960
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Maximum Mileage :"
         Height          =   255
         Index           =   6
         Left            =   120
         TabIndex        =   35
         Top             =   6600
         Width           =   1455
      End
      Begin VB.Label Label1 
         Caption         =   "Description :"
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   34
         Top             =   1680
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Itinerary Code :"
         Height          =   255
         Index           =   4
         Left            =   120
         TabIndex        =   33
         Top             =   375
         Width           =   1215
      End
      Begin VB.Label Label1 
         Caption         =   "City :"
         Height          =   255
         Index           =   3
         Left            =   840
         TabIndex        =   32
         Top             =   750
         Width           =   495
      End
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      Height          =   375
      Left            =   12240
      TabIndex        =   22
      Top             =   8400
      Width           =   1215
   End
   Begin VB.Frame fme 
      Caption         =   "Itinerary List :"
      Height          =   5175
      Index           =   1
      Left            =   120
      TabIndex        =   27
      Top             =   3600
      Width           =   6255
      Begin MSFlexGridLib.MSFlexGrid grdItinerary 
         Height          =   4815
         Left            =   120
         TabIndex        =   10
         Top             =   240
         Width           =   6015
         _ExtentX        =   10610
         _ExtentY        =   8493
         _Version        =   393216
         SelectionMode   =   1
         AllowUserResizing=   1
      End
   End
   Begin VB.Frame fme 
      Caption         =   "Search :"
      Height          =   3375
      Index           =   0
      Left            =   120
      TabIndex        =   23
      Top             =   120
      Width           =   4935
      Begin VB.Frame fme 
         Caption         =   "Status :"
         Height          =   615
         Index           =   3
         Left            =   120
         TabIndex        =   30
         Top             =   1320
         Width           =   3495
         Begin VB.OptionButton optStatus 
            Caption         =   "All"
            Height          =   255
            Index           =   2
            Left            =   2520
            TabIndex        =   5
            Top             =   240
            Width           =   735
         End
         Begin VB.OptionButton optStatus 
            Caption         =   "Closed"
            Height          =   255
            Index           =   1
            Left            =   1200
            TabIndex        =   4
            Top             =   240
            Width           =   855
         End
         Begin VB.OptionButton optStatus 
            Caption         =   "Open"
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   3
            Top             =   240
            Value           =   -1  'True
            Width           =   855
         End
      End
      Begin VB.TextBox txtItinSearch 
         Height          =   285
         Left            =   1680
         MaxLength       =   25
         TabIndex        =   0
         Top             =   240
         Width           =   3015
      End
      Begin VB.ComboBox cboCity 
         Height          =   315
         Left            =   960
         TabIndex        =   2
         Top             =   960
         Width           =   3735
      End
      Begin VB.ComboBox cboCountry 
         Height          =   315
         Left            =   960
         TabIndex        =   1
         Top             =   600
         Width           =   3735
      End
      Begin VB.Frame fme 
         Caption         =   "Order Results By :"
         Height          =   735
         Index           =   2
         Left            =   120
         TabIndex        =   29
         Top             =   2040
         Width           =   4215
         Begin VB.OptionButton opt 
            Caption         =   "Itinerary Code"
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   6
            Top             =   360
            Value           =   -1  'True
            Width           =   1335
         End
         Begin VB.OptionButton opt 
            Caption         =   "Country"
            Height          =   255
            Index           =   1
            Left            =   1560
            TabIndex        =   7
            Top             =   360
            Width           =   975
         End
         Begin VB.OptionButton opt 
            Caption         =   "City"
            Height          =   255
            Index           =   2
            Left            =   2640
            TabIndex        =   8
            Top             =   360
            Width           =   855
         End
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "Search"
         Height          =   375
         Left            =   120
         TabIndex        =   9
         Top             =   2880
         Width           =   1215
      End
      Begin VB.Label Label1 
         Caption         =   "City :"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   26
         Top             =   960
         Width           =   495
      End
      Begin VB.Label Label1 
         Caption         =   "Country :"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   25
         Top             =   600
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Itinerary Code Like :"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   24
         Top             =   240
         Width           =   1455
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   0
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Edit"
      Index           =   1
      Visible         =   0   'False
      Begin VB.Menu edtmnu 
         Caption         =   "&Copy"
         Index           =   0
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   2
      Begin VB.Menu ldrmnu 
         Caption         =   "&Add "
         Index           =   0
      End
      Begin VB.Menu ldrmnu 
         Caption         =   "&Modify"
         Index           =   1
      End
      Begin VB.Menu ldrmnu 
         Caption         =   "&Delete"
         Index           =   2
      End
      Begin VB.Menu ldrmnu 
         Caption         =   "&Save As..."
         Index           =   3
      End
      Begin VB.Menu ldrmnu 
         Caption         =   "&Import into package item"
         Index           =   4
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Report"
      Index           =   3
      Begin VB.Menu rptmnu 
         Caption         =   "&Itinerary Used In..."
         Index           =   0
      End
   End
End
Attribute VB_Name = "frmItin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading         As Boolean
Dim prvRead         As Boolean
Dim prvModify       As Boolean
Dim prvDelete       As Boolean
Dim vAdd            As Boolean
Dim vModify         As Boolean
Dim vDelete         As Boolean
Dim vSaveAs         As Boolean
Dim doubleclick     As Boolean

' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub cboCity_KeyPress(KeyAscii As Integer)
Dim txtSQL$

    If KeyAscii = 13 Then
        If cboCity.ListIndex >= 0 Then Exit Sub
        If Len(Trim$(cboCity.Text)) <= 0 Then Exit Sub
        If cboCountry.ListIndex >= 0 Then
            txtSQL$ = "SELECT city_id, city_name FROM dbo.city WHERE country_id = " & cboCountry.ItemData(cboCountry.ListIndex) & " AND city_name like '" & Trim(FixQuote(cboCity.Text)) & "%' ORDER BY city_name"
        Else
            txtSQL$ = "SELECT city_id, city_name FROM dbo.city WHERE city_name like '" & Trim(FixQuote(cboCity.Text)) & "%' ORDER BY city_name"
        End If
        Call LoadBox(cboCity, txtSQL$, 0)
    End If
End Sub

Private Sub cboCity_LostFocus()
Dim txtSQL$

    If cboCity.ListIndex >= 0 Then Exit Sub
    If Len(Trim$(cboCity.Text)) <= 0 Then Exit Sub
    If cboCountry.ListIndex >= 0 Then
        txtSQL$ = "SELECT city_id, city_name FROM dbo.city WHERE country_id = " & cboCountry.ItemData(cboCountry.ListIndex) & " AND city_name like '" & Trim(FixQuote(cboCity.Text)) & "%' ORDER BY city_name"
    Else
        txtSQL$ = "SELECT city_id, city_name FROM dbo.city WHERE city_name like '" & Trim(FixQuote(cboCity.Text)) & "%' ORDER BY city_name"
    End If
    Call LoadBox(cboCity, txtSQL$, 0)
End Sub

Private Sub cboCountry_KeyPress(KeyAscii As Integer)
Dim txtSQL$
    
    If KeyAscii = 13 Then
        If cboCountry.ListIndex >= 0 Then Exit Sub
        If Len(Trim$(cboCountry.Text)) <= 0 Then Exit Sub
        txtSQL$ = "SELECT DISTINCT country_id, rtrim(country_name) FROM dbo.country WHERE country_name like '" & FixQuote(Trim$(cboCountry.Text)) & "%' ORDER by rtrim(country_name)"
        Call LoadBox(cboCountry, txtSQL$, 0)
    End If
End Sub

Private Sub cboCountry_LostFocus()
Dim txtSQL$

    If cboCountry.ListIndex >= 0 Then Exit Sub
    If Len(Trim$(cboCountry.Text)) <= 0 Then Exit Sub
    txtSQL$ = "SELECT DISTINCT country_id, rtrim(country_name) FROM dbo.country WHERE country_name like '" & FixQuote(Trim$(cboCountry.Text)) & "%' ORDER by rtrim(country_name)"
    Call LoadBox(cboCountry, txtSQL$, 0)
End Sub

Private Sub cboItineraryCity_KeyPress(KeyAscii As Integer)
Dim txtSQL$

    If KeyAscii = 13 Then
        If cboItineraryCity.ListIndex >= 0 Then Exit Sub
        If Len(Trim$(cboItineraryCity.Text)) <= 0 Then Exit Sub
        txtSQL$ = "SELECT city_id, city_name FROM dbo.city_view WHERE city_name like '" & Trim(FixQuote(cboItineraryCity.Text)) & "%' ORDER BY city_name"
        Call LoadBox(cboItineraryCity, txtSQL$, 0)
    End If

End Sub

Private Sub cboItineraryCity_LostFocus()
Dim txtSQL$

    If cboItineraryCity.ListIndex >= 0 Then Exit Sub
    If Len(Trim$(cboItineraryCity.Text)) <= 0 Then Exit Sub
    txtSQL$ = "SELECT city_id, city_name FROM dbo.city_view WHERE city_name like '" & Trim(FixQuote(cboItineraryCity.Text)) & "%' ORDER BY city_name"
    Call LoadBox(cboItineraryCity, txtSQL$, 0)
End Sub

Private Sub cmdClose_Click()
    If txtCallingProgram = "PACKAGE" Then
        Me.Hide
    Else
        Unload Me
    End If
End Sub


Private Sub cmdSave_Click()
Dim txtSQL$
    
    If Len(Trim$(txtItinerary.Text)) <= 0 Then
        Call MsgBox("Enter an itinerary code before saving.", vbExclamation, GetAppTitle)
        Exit Sub
    End If

    If cboItineraryCity.ListIndex < 0 Then
        Call MsgBox("Select a city before saving.", vbExclamation, GetAppTitle)
        Exit Sub
    End If
    
    If Not IsNumeric(txtItineraryMaxMileage.Text) Or Not IsNumeric(txtItineraryTotalTime.Text) Then
        Call MsgBox("Enter a valid Max Mileage or Total Time before saving.", vbExclamation, GetAppTitle)
        Exit Sub
    End If
    
    If Len(Trim$(txtItineraryDescription.Text)) <= 0 Then
        Call MsgBox("Enter a description before saving.", vbExclamation, GetAppTitle)
        Exit Sub
    End If
    
    If vModify = True Then
        txtSQL$ = "UPDATE dbo.itinerary_header SET itinerary_id = '" & FixQuote(Trim$(UCase(txtItinerary.Text))) & "',"
        txtSQL$ = txtSQL$ & " trip_id = 0,"
        txtSQL$ = txtSQL$ & " city_id = " & cboItineraryCity.ItemData(cboItineraryCity.ListIndex) & ","
        txtSQL$ = txtSQL$ & " max_mileage = " & Trim$(txtItineraryMaxMileage.Text) & ","
        txtSQL$ = txtSQL$ & " total_time = " & Trim$(txtItineraryTotalTime.Text) & ","
        txtSQL$ = txtSQL$ & " web_page = '" & Trim$(txtItineraryWebPage.Text) & "',"
        txtSQL$ = txtSQL$ & " Description = '" & FixQuote(Trim$(txtItineraryDescription.Text)) & "',"
        txtSQL$ = txtSQL$ & " remarks = '" & FixQuote(Trim$(txtItineraryRemarks.Text)) & "',"
        If optItineraryStatus(0).Value = True Then   'Status = Open
            txtSQL$ = txtSQL$ & " status = 1"
        Else    'Status = Closed
            txtSQL$ = txtSQL$ & " status = 0"
        End If
        txtSQL$ = txtSQL$ & " WHERE itinerary_id = '" & grdItinerary.TextMatrix(grdItinerary.rowsel, 1) & "' AND trip_id = 0 AND id = " & CInt(txtItineraryID.Text)
    ElseIf vAdd = True Then
        txtSQL$ = "SELECT itinerary_id FROM dbo.itinerary_header WHERE itinerary_id = '" & Trim$(txtItinerary.Text) & "' AND trip_id = 0 AND id = 0"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Call MsgBox("Itinerary " & txtItinerary.Text & " already exists and cannot be saved.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        txtSQL$ = "INSERT INTO dbo.itinerary_header(itinerary_id, trip_id, city_id,"
        txtSQL$ = txtSQL$ & " max_mileage, total_time, web_page, description, remarks, status, id)"
        txtSQL$ = txtSQL$ & " VALUES ("
        txtSQL$ = txtSQL$ & " '" & FixQuote(Trim$(UCase(txtItinerary.Text))) & "', 0,"
        txtSQL$ = txtSQL$ & " " & cboItineraryCity.ItemData(cboItineraryCity.ListIndex) & "," & Trim$(txtItineraryMaxMileage.Text) & ","
        txtSQL$ = txtSQL$ & " " & Trim$(txtItineraryTotalTime.Text) & ","
        txtSQL$ = txtSQL$ & " '" & Trim$(txtItineraryWebPage.Text) & "', '" & FixQuote(Trim$(txtItineraryDescription.Text)) & "', '" & FixQuote(Trim$(txtItineraryRemarks.Text)) & "', "
        If optItineraryStatus(0).Value = True Then   'Status = Open
            txtSQL$ = txtSQL$ & "1, 0)"
        Else    'Status = Closed
            txtSQL$ = txtSQL$ & "0, 0)"
        End If
    ElseIf vSaveAs = True Then
        txtSQL$ = "SELECT itinerary_id FROM dbo.itinerary_header WHERE itinerary_id = '" & Trim$(txtItinerary.Text) & "' AND trip_id = 0 AND id = 0"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Call MsgBox("Itinerary " & txtItinerary.Text & " already exists and cannot be saved.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        txtSQL$ = "INSERT INTO dbo.itinerary_header(itinerary_id, trip_id, city_id,"
        txtSQL$ = txtSQL$ & " max_mileage, total_time, web_page, description, remarks, status, id)"
        txtSQL$ = txtSQL$ & " VALUES ("
        txtSQL$ = txtSQL$ & " '" & FixQuote(Trim$(UCase(txtItinerary.Text))) & "', 0,"
        txtSQL$ = txtSQL$ & " " & cboItineraryCity.ItemData(cboItineraryCity.ListIndex) & "," & Trim$(txtItineraryMaxMileage.Text) & ","
        txtSQL$ = txtSQL$ & " " & Trim$(txtItineraryTotalTime.Text) & ","
        txtSQL$ = txtSQL$ & " '" & Trim$(txtItineraryWebPage.Text) & "', '" & FixQuote(Trim$(txtItineraryDescription.Text)) & "', '" & FixQuote(Trim$(txtItineraryRemarks.Text)) & "', "
        If optItineraryStatus(0).Value = True Then   'Status = Open
            txtSQL$ = txtSQL$ & "1, 0)"
        Else    'Status = Closed
            txtSQL$ = txtSQL$ & "0, 0)"
        End If
    Else
        Exit Sub
    End If
    gDB.BeginTrans
    If ATTEMPT(0, TRANSACTION, txtSQL$, True) < 0 Then
        gDB.RollbackTrans
        Call MsgBox("Itinerary was NOT saved due to an error. Please try again.", vbExclamation, GetAppTitle)
        Exit Sub
    End If
    gDB.CommitTrans
        
    Call MsgBox("Itinerary has been saved.", vbOKOnly, GetAppTitle)
    
    fmeItineraryDetails.enabled = False
    
    If vSaveAs = True Then
        txtItinSearch.Text = txtItinerary.Text
        
        Call cmdSearch_Click
        
        Exit Sub
    End If
    
    If vAdd = True Then
        txtItinSearch.Text = txtItinerary.Text
        cboCity.clear
        cboCountry.clear
        optStatus(0).Value = True
        
        txtItinerary.Text = ""
        cboItineraryCity.clear
        optItineraryStatus(0).Value = True
        txtItineraryDescription.Text = ""
        txtItineraryMaxMileage.Text = "0"
        txtItineraryTotalTime.Text = "0.0"
        txtItineraryWebPage.Text = ""
        txtItineraryRemarks.Text = ""
        
        txtItinerary.enabled = False
        cboItineraryCity.enabled = False
        fme(4).enabled = False
        optItineraryStatus(0).enabled = False
        optItineraryStatus(1).enabled = False
        cmdSpellCheck.enabled = False
        txtItineraryDescription.enabled = False
        txtItineraryMaxMileage.enabled = False
        txtItineraryTotalTime.enabled = False
        txtItineraryWebPage.enabled = False
        txtItineraryRemarks.enabled = False
        cmdSave.enabled = False
        
        Call cmdSearch_Click
        
        Exit Sub
    End If
    
    txtItinerary.enabled = False
    cboItineraryCity.enabled = False
    fme(4).enabled = False
    optItineraryStatus(0).enabled = False
    optItineraryStatus(1).enabled = False
    cmdSpellCheck.enabled = False
    txtItineraryDescription.enabled = False
    txtItineraryMaxMileage.enabled = False
    txtItineraryTotalTime.enabled = False
    txtItineraryWebPage.enabled = False
    txtItineraryRemarks.enabled = False
    cmdSave.enabled = False
    
End Sub

Private Sub cmdSearch_Click()
Dim searchStr As String
Dim txtSQL As String
Dim x As Integer

    txtItinerary.Text = ""
    cboItineraryCity.clear
    optItineraryStatus(0).Value = True
    txtItineraryDescription.Text = ""
    txtItineraryMaxMileage.Text = "0"
    txtItineraryTotalTime.Text = "0.0"
    txtItineraryWebPage.Text = ""
    txtItineraryRemarks.Text = ""

    If Trim(txtItinSearch.Text) = "" And cboCountry.ListIndex < 0 And cboCity.ListIndex < 0 Then
        MsgBox "Please enter at least one selection criteria (itinerary code/country/city).", vbOKOnly, GetAppTitle
        Exit Sub
    End If

    searchStr = ""
    
    If Trim(txtItinSearch.Text) <> "" Then
        searchStr = " and itinerary_id like '" & Trim(FixQuote(txtItinSearch.Text)) & "%'"
    End If
    If cboCountry.ListIndex > -1 Then
        searchStr = searchStr & " and country_id = " & cboCountry.ItemData(cboCountry.ListIndex)
    End If
    If cboCity.ListIndex > -1 Then
        searchStr = searchStr & " and city_id = " & cboCity.ItemData(cboCity.ListIndex)
    End If
    If optStatus(0).Value = True Then
        searchStr = searchStr & " and status = 1"
    ElseIf optStatus(1).Value = True Then
        searchStr = searchStr & " and status = 0"
    End If
    
    txtSQL$ = "SELECT 0, itinerary_id, country_name, city_name, " & _
        "CASE status WHEN 1 THEN 'Open' ELSE 'Closed' END As status, id " & _
        "FROM dbo.itinerary_header_view WHERE trip_id = 0 " & searchStr$
        
    If opt(0).Value = True Then
        txtSQL$ = txtSQL$ & " ORDER BY itinerary_id, country_name, city_name, status"
    ElseIf opt(1).Value = True Then
        txtSQL$ = txtSQL$ & " ORDER BY country_name, city_name, itinerary_id, status"
    ElseIf opt(2).Value = True Then
        txtSQL$ = txtSQL$ & " ORDER BY city_name, country_name, itinerary_id, status"
    End If
    
    Call LoadGrid(grdItinerary, txtSQL$, "Itinerary" & vbTab & "Country" & vbTab & "City" & vbTab & "Status" & vbTab & "ID")
    If grdItinerary.TextMatrix(1, 1) <> "" Then
        grdItinerary.rowsel = 1
        grdItinerary.row = 1       'start row selection
        grdItinerary.rowsel = 1   'end row selection
        grdItinerary.col = 0          'start column selection
        grdItinerary.ColSel = 5      'end row selection

        Call grdItinerary_Click
    End If
    
    fmeItineraryDetails.enabled = False
    
    txtItinerary.enabled = False
    cboItineraryCity.enabled = False
    fme(4).enabled = False
    optItineraryStatus(0).enabled = False
    optItineraryStatus(1).enabled = False
    cmdSpellCheck.enabled = False
    txtItineraryDescription.enabled = False
    txtItineraryMaxMileage.enabled = False
    txtItineraryTotalTime.enabled = False
    txtItineraryWebPage.enabled = False
    txtItineraryRemarks.enabled = False
    cmdSave.enabled = False
    
End Sub

Private Sub cmdSpellCheck_Click()
Dim oldText As String
Dim newText As String
Dim mResp   As Integer
    
    If Len(Trim$(txtItineraryDescription.Text)) > 0 Then
        oldText = Trim$(txtItineraryDescription.Text)
        CheckTheSpelling oldText, newText
        txtItineraryDescription.Text = newText
    End If
End Sub

Private Sub edtmnu_Click(Index As Integer)
    Select Case Index
    Case 0:  'copy
        If TypeOf Screen.ActiveControl Is TextBox Then
            Clipboard.SetText Screen.ActiveControl.SelText
        End If
    End Select
End Sub

Private Sub flemnu_Click(Index As Integer)
    If Index = 0 Then Unload Me
End Sub

Private Sub Form_Activate()

    Dim txtSQL$
    On Error Resume Next
    
    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If
    If prvModify Then
        Me.ldrmnu(0).enabled = True
        Me.ldrmnu(1).enabled = True
        Me.ldrmnu(3).enabled = True
    Else
        Me.ldrmnu(0).enabled = False
        Me.ldrmnu(1).enabled = False
        Me.ldrmnu(3).enabled = False
    End If
    If prvDelete Then
        Me.ldrmnu(2).enabled = True
    Else
        Me.ldrmnu(2).enabled = False
    End If
    
    'Enable/disable menu item to import itinerary code into package layout item
    If CInt(txtMode.Text) = "0" Then
        Me.ldrmnu(4).enabled = False
        Me.ldrmnu(4).Visible = False
    ElseIf CInt(txtMode.Text) = "1" Then
        Me.ldrmnu(4).enabled = True
        Me.ldrmnu(4).Visible = True
    End If
    
End Sub
Private Sub Form_Load()

    Loading = True
    
    grdItinerary.Cols = 6
    
    grdItinerary.row = 0
    grdItinerary.ColWidth(0) = 0  'ID (hidden)
    grdItinerary.ColWidth(1) = 2350  'Itinerary Code
    grdItinerary.ColAlignment(1) = flexAlignLeftTop
    grdItinerary.ColWidth(2) = 1400  'Country
    grdItinerary.ColAlignment(2) = flexAlignLeftTop
    grdItinerary.ColWidth(3) = 1400  'City
    grdItinerary.ColAlignment(3) = flexAlignLeftTop
    grdItinerary.ColWidth(4) = 900  'Status
    grdItinerary.ColAlignment(4) = flexAlignLeftTop
    grdItinerary.ColWidth(5) = 0  'ID (hidden)
    
    grdItinerary.row = 1
    
    cboCountry.clear
    cboCity.clear
    cboItineraryCity.clear
    
    fmeItineraryDetails.enabled = False
    
    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub grdItinerary_Click()
Dim txtSQL As String

    If doubleclick = False Then
       
        txtItinerary.Text = ""
        txtItineraryID.Text = "0"
        cboItineraryCity.clear
        txtItineraryDescription.Text = ""
        txtItineraryMaxMileage.Text = "0"
        txtItineraryTotalTime.Text = "0.0"
        txtItineraryWebPage.Text = ""
        txtItineraryRemarks.Text = ""
    
        If grdItinerary.TextMatrix(grdItinerary.rowsel, 1) = "" Then Exit Sub
        
        grdItinerary.col = 0          'start column selection
        grdItinerary.ColSel = 5      'end row selection
        
        txtSQL = "SELECT itinerary_id, city_id, city_name, country_name, description, max_mileage, total_time, web_page, remarks, id , status " & _
            "FROM dbo.itinerary_header_view " & _
            "WHERE trip_id = 0 AND itinerary_id = '" & grdItinerary.TextMatrix(grdItinerary.rowsel, 1) & "' AND id = " & grdItinerary.TextMatrix(grdItinerary.rowsel, 5)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            txtItinerary.Text = RECSET(0)("itinerary_id")
            txtItineraryID.Text = RECSET(0)("id")
    
            cboItineraryCity.AddItem Trim(RECSET(0)("city_name")) & ", " & Trim(RECSET(0)("country_name"))
            cboItineraryCity.ItemData(cboItineraryCity.NewIndex) = RECSET(0)("city_id")
            cboItineraryCity.ListIndex = cboItineraryCity.NewIndex
            
            If RECSET(0)("status") = True Then 'Open Status
                optItineraryStatus(0).Value = True
            Else
                optItineraryStatus(1).Value = True
            End If
            txtItineraryDescription.Text = RECSET(0)("description")
            txtItineraryMaxMileage.Text = RECSET(0)("max_mileage")
            txtItineraryTotalTime.Text = RECSET(0)("total_time")
            txtItineraryWebPage.Text = RECSET(0)("web_page")
            txtItineraryRemarks.Text = RECSET(0)("remarks")
        End If
    
        fmeItineraryDetails.enabled = False
        
        txtItinerary.enabled = False
        cboItineraryCity.enabled = False
        fme(4).enabled = False
        optItineraryStatus(0).enabled = False
        optItineraryStatus(1).enabled = False
        cmdSpellCheck.enabled = False
        txtItineraryDescription.enabled = False
        txtItineraryMaxMileage.enabled = False
        txtItineraryTotalTime.enabled = False
        txtItineraryWebPage.enabled = False
        txtItineraryRemarks.enabled = False
        cmdSave.enabled = False
    End If
    
    doubleclick = False

End Sub

Private Sub grdItinerary_DblClick()

    doubleclick = True
    
    'modify itinerary
    Call ldrmnu_click(1)
    
End Sub

Private Sub grdItinerary_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = vbRightButton Then
        PopupMenu mnu(2)
    End If
End Sub

Private Sub grdItinerary_SelChange()
    With grdItinerary
        .row = .rowsel
        .col = 0
        .ColSel = .Cols - 1
    End With
End Sub

Private Sub ldrmnu_click(Index As Integer)
Dim rcom$, txtSQL$
Dim cib     As New clsInputBox
Dim m       As VbMsgBoxResult

    vAdd = False
    vModify = False
    vDelete = False
    vSaveAs = False

    If Index = 1 Or Index = 2 Or Index = 3 Or Index = 4 Then
        If grdItinerary.TextMatrix(grdItinerary.rowsel, 1) = "" Then Exit Sub   'nothing selected
    End If
    
    Select Case Index
    Case 0:   'Add Itinerary
        vAdd = True
        
        fmeItineraryDetails.enabled = True
        
        txtItinerary.enabled = True
        cboItineraryCity.enabled = True
        fme(4).enabled = True
        optItineraryStatus(0).enabled = True
        optItineraryStatus(1).enabled = True
        cmdSpellCheck.enabled = True
        txtItineraryDescription.enabled = True
        txtItineraryMaxMileage.enabled = True
        txtItineraryTotalTime.enabled = True
        txtItineraryWebPage.enabled = True
        txtItineraryRemarks.enabled = True
        cmdSave.enabled = True
        
        txtItinerary.Text = ""
        txtItineraryID.Text = "0"
        cboItineraryCity.clear
        txtItineraryDescription.Text = ""
        txtItineraryMaxMileage.Text = "0"
        txtItineraryTotalTime.Text = "0.0"
        txtItineraryWebPage.Text = ""
        txtItineraryRemarks.Text = ""
        
        txtItinerary.SetFocus
        
    Case 1:   'Modify Itinerary
        
        fmeItineraryDetails.enabled = True
        
        txtItinerary.enabled = True
        cboItineraryCity.enabled = True
        fme(4).enabled = True
        optItineraryStatus(0).enabled = True
        optItineraryStatus(1).enabled = True
        cmdSpellCheck.enabled = True
        txtItineraryDescription.enabled = True
        txtItineraryMaxMileage.enabled = True
        txtItineraryTotalTime.enabled = True
        txtItineraryWebPage.enabled = True
        txtItineraryRemarks.enabled = True
        cmdSave.enabled = True
            
        txtItinerary.SetFocus
        
        vModify = True
                
    Case 2: 'Delete itinerary
            
        fmeItineraryDetails.enabled = False
        
        txtItinerary.enabled = False
        cboItineraryCity.enabled = False
        fme(4).enabled = False
        optItineraryStatus(0).enabled = False
        optItineraryStatus(1).enabled = False
        cmdSpellCheck.enabled = False
        txtItineraryDescription.enabled = False
        txtItineraryMaxMileage.enabled = False
        txtItineraryTotalTime.enabled = False
        txtItineraryWebPage.enabled = False
        txtItineraryRemarks.enabled = False
        cmdSave.enabled = False
        
        vDelete = True
        
        If MsgBox("Are you sure you want to DELETE this itinerary code[" & grdItinerary.TextMatrix(grdItinerary.rowsel, 1) & "]?", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If
        
        txtSQL$ = "select top 1 itinerary_id from dbo.contract_detail_itinerary where itinerary_id = '" & Trim$(grdItinerary.TextMatrix(grdItinerary.rowsel, 1)) & "'"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Call MsgBox("This itinerary is used in contracts.  It can not be deleted at this time.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        txtSQL$ = "select top 1 itinerary_id from dbo.package_detail where itinerary_id = '" & Trim$(grdItinerary.TextMatrix(grdItinerary.rowsel, 1)) & "'"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Call MsgBox("This itinerary is used in packages.  It can not be deleted at this time.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        txtSQL$ = "select top 1 itinerary_id from dbo.trip_detail_itinerary where itinerary_id = '" & Trim$(grdItinerary.TextMatrix(grdItinerary.rowsel, 1)) & "'"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Call MsgBox("This itinerary is used in reservations.  It can not be deleted at this time.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
    
        txtSQL$ = "DELETE FROM dbo.itinerary_header WHERE itinerary_id = '" & grdItinerary.TextMatrix(grdItinerary.rowsel, 1) & "' AND trip_id = 0 AND id = " & grdItinerary.TextMatrix(grdItinerary.rowsel, 5)
        gDB.BeginTrans
        If ATTEMPT(0, TRANSACTION, txtSQL$, True) < 0 Then
            gDB.RollbackTrans
            Call MsgBox("Itinerary was NOT deleted due to an error. Please try again.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        gDB.CommitTrans
        
        Call cmdSearch_Click
        
        Call MsgBox("Itinerary has been deleted.", vbOKOnly, GetAppTitle)
                        
    Case 3: 'Save As...
    
        vSaveAs = True
    
        With cib
            .Initialise
            .BoxCaption = "Save As"
            .BoxPromptText = "Enter a New Itinerary Code:"
            .BoxDataType = ibxText
            .TextLengthMax = 25
            .TextLengthMin = 1
            .UseTextLengthRange = True
            .ConvertUppercase = True
            .InputBoxValue txtItinerary.Text, rcom$, m
        End With
        If m = vbCancel Then Exit Sub
        txtItinerary.Text = rcom$
        
        Call cmdSave_Click
    
        Exit Sub
    
    Case 4: 'Import itinerary code into package layout item
        txtLayoutItinerary.Text = grdItinerary.TextMatrix(grdItinerary.rowsel, 1)
        Me.Hide
        
    End Select

End Sub

Private Sub rptmnu_Click(Index As Integer)
Dim cib As New clsInputBox
Dim m   As VbMsgBoxResult
Dim rcom$
Dim startDate As String
Dim txtSQL As String
Dim rcds As Integer

    On Error GoTo ErrHandler

    If Index = 0 Then
        If grdItinerary.TextMatrix(grdItinerary.rowsel, 1) = "" Then Exit Sub   'nothing selected
        
        'startDate = InputBox("Enter the Reservation Item From Date (dd mmm yyyy) [OPTIONAL] :", "Reservation Item From Date", "")
        
        With cib
            .BoxCaption = "Reservation item From Date (OPTIONAL)"
            .BoxPromptText = "Enter the reservation item From Date (dd mmm yyyy) :"
            .BoxDataType = ibxText
            .ShowCancelDialog = True
            .InputBoxValue Format(Now(), gDateFmt), rcom$, m
        End With
        If m <> vbCancel Then
            startDate = rcom$
        Else
            Exit Sub
        End If
                
        'Build SQL command
        txtSQL = "exec dbo.usp_OdyAdmin_itinerary_used_in '" & Trim$(grdItinerary.TextMatrix(grdItinerary.rowsel, 1)) & "'"
        If startDate = "" Then
            txtSQL = txtSQL & ", ''"
        Else
            txtSQL = txtSQL & ", '" & startDate & "'"
        End If
                       
        SetMousePointer vb6Hourglass
        
        'Execute the SQL process
        rcds = ATTEMPT(0, QUERY, txtSQL, True)
        If rcds > 0 Then
            'Display the results in Excel
            Call ExportToExcel(RECSET(0))
        Else
            SetMousePointer vb6Default
            Call MsgBox("No records found. Process Completed.", vbExclamation, GetAppTitle)
        End If
        
        SetMousePointer vb6Default
        
    End If
    
    Exit Sub
    
ErrHandler:
    SetMousePointer vb6Default
    Call MsgBox("The process failed due to an error. Please try again.", vbExclamation, GetAppTitle)
    
End Sub
Private Sub CheckTheSpelling(spellText As String, newText As String)
    
Dim oWord       As Word.application
Dim oTmpDoc     As Word.Document
Dim lOrigTop    As Long
Dim selLen      As Long
    
    On Error GoTo CTS_ERR
    
    Set oWord = CreateObject("Word.Application")
    Set oTmpDoc = oWord.Documents.Add
    oWord.Visible = True
   ' Position Word off screen to avoid having document visible...
    lOrigTop = oWord.Top
    oWord.WindowState = 0
    oWord.Top = -3000

    selLen = Len(spellText)
    Clipboard.clear
    Clipboard.SetText spellText

    With oTmpDoc
        .Content.Paste
        .Activate
        .CheckSpelling
        .Content.Copy
        newText = Trim$(Clipboard.GetText(vbCFText))
        .Saved = True
        .Close
      End With
      
CTS_END:
    On Error Resume Next
    Set oTmpDoc = Nothing
    oWord.Top = lOrigTop
    oWord.Quit
    Set oWord = Nothing
    Exit Sub

CTS_ERR:
    Ehandler Err.Number, Err.Description
    GoTo CTS_END
End Sub

Private Sub txtItinerary_KeyPress(KeyAscii As Integer)
    KeyAscii = cv.UCaseAscii(KeyAscii)
End Sub

Private Sub txtItinSearch_KeyPress(KeyAscii As Integer)
    KeyAscii = cv.UCaseAscii(KeyAscii)
    
    If KeyAscii = 13 Then
        Call cmdSearch_Click
    End If
End Sub
