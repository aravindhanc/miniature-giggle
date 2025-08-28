VERSION 5.00
Begin VB.Form frmAddHotelDep 
   Caption         =   "Add Hotel Departure"
   ClientHeight    =   4140
   ClientLeft      =   3135
   ClientTop       =   3360
   ClientWidth     =   6870
   LinkTopic       =   "Form1"
   ScaleHeight     =   4140
   ScaleWidth      =   6870
   Begin VB.ComboBox cmbSeason 
      Height          =   315
      Left            =   1800
      TabIndex        =   16
      Text            =   "cmbSeason"
      Top             =   1080
      Width           =   1815
   End
   Begin VB.ListBox lstGroup 
      Height          =   2205
      ItemData        =   "frmAddHotelDep.frx":0000
      Left            =   1800
      List            =   "frmAddHotelDep.frx":0002
      MultiSelect     =   1  'Simple
      TabIndex        =   15
      Top             =   1800
      Width           =   1815
   End
   Begin VB.ComboBox cmbTour 
      Height          =   315
      Left            =   1800
      TabIndex        =   13
      Text            =   "cmbTour"
      Top             =   1440
      Width           =   1815
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   2
      Left            =   5160
      MaxLength       =   20
      TabIndex        =   12
      Top             =   1800
      Width           =   1575
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   1
      Left            =   5160
      MaxLength       =   20
      TabIndex        =   11
      Top             =   1455
      Width           =   1575
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   0
      Left            =   5160
      TabIndex        =   10
      Top             =   1110
      Width           =   1575
   End
   Begin VB.ComboBox cmbAllot 
      Height          =   315
      Left            =   1800
      TabIndex        =   9
      Text            =   "cmbAllot"
      Top             =   480
      Width           =   2535
   End
   Begin VB.ComboBox cmbInvPool 
      Height          =   315
      Left            =   1800
      TabIndex        =   8
      Text            =   "cmbInvPool"
      Top             =   120
      Width           =   2535
   End
   Begin VB.CommandButton btnSel 
      Caption         =   "Close"
      Height          =   375
      Index           =   2
      Left            =   5760
      TabIndex        =   7
      Top             =   3630
      Width           =   975
   End
   Begin VB.CommandButton btnSel 
      Caption         =   "Save"
      Height          =   375
      Index           =   0
      Left            =   4560
      TabIndex        =   6
      Top             =   3630
      Width           =   975
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Season:"
      Height          =   255
      Left            =   840
      TabIndex        =   17
      Top             =   1080
      Width           =   855
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Tour:"
      Height          =   255
      Index           =   6
      Left            =   480
      TabIndex        =   14
      Top             =   1440
      Width           =   1215
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000005&
      X1              =   15
      X2              =   6720
      Y1              =   975
      Y2              =   975
   End
   Begin VB.Line Line1 
      BorderColor     =   &H8000000C&
      X1              =   0
      X2              =   6720
      Y1              =   960
      Y2              =   960
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Current Allotment:"
      Height          =   255
      Index           =   5
      Left            =   3720
      TabIndex        =   5
      Top             =   1800
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Original Allotment:"
      Height          =   255
      Index           =   4
      Left            =   3720
      TabIndex        =   4
      Top             =   1455
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Days:"
      Height          =   255
      Index           =   3
      Left            =   3960
      TabIndex        =   3
      Top             =   1110
      Width           =   1095
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Allotment ID:"
      Height          =   255
      Index           =   2
      Left            =   600
      TabIndex        =   2
      Top             =   480
      Width           =   1095
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Group:"
      Height          =   255
      Index           =   1
      Left            =   720
      TabIndex        =   1
      Top             =   1815
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Inventory Pool:"
      Height          =   255
      Index           =   0
      Left            =   600
      TabIndex        =   0
      Top             =   120
      Width           =   1095
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Save"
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
   Begin VB.Menu mnu 
      Caption         =   "&Help"
      Index           =   1
      Begin VB.Menu hlpmnu 
         Caption         =   "&Contents"
         Checked         =   -1  'True
         Index           =   0
      End
      Begin VB.Menu hlpmnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu hlpmnu 
         Caption         =   "&About"
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmAddHotelDep"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Loading As Boolean
Dim txtSQL$
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub btnsel_Click(Index As Integer)
    Dim txtSQL$
    Dim rcds&, reply&
    Dim character   As String
    Dim tDate As String
    Dim j   As Integer
    Dim x   As Integer
    Dim y As Integer
    Dim daylist As Collection           'days to create inventory for
    Dim day As Variant                  'individual day in collection
    Dim strtemp As String               'temp storage space for building numbers
    Dim hyphenencountered As Boolean    'parsing daylist
    Dim Selected As Boolean             'test a dep date has been selected
    
    Select Case Index:
    Case 0:     'Save

        'Validate all data entered
        If cmbInvPool.ListIndex <= 0 Then
            Call MsgBox("Please select an Inventory Pool", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        If txt(1).Text = "" Then
            Call MsgBox("Please enter an allotment quantity.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        If cmbAllot.ListIndex < 0 Then
            Call MsgBox("Please select an allotment code", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        If lstGroup.ListIndex < 0 Then
            Call MsgBox("Please select a Tour Group.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
               
        'parse txt(1).text (day) for commas and dashes
        'and store days in daylist collection
        Set daylist = New Collection
        If txt(0).Text = "" Then
            Call MsgBox("Please enter days to create inventory for", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        For y = 1 To Len(txt(0).Text) + 1
            character = mId(txt(0).Text, y, 1)
            If y = Len(txt(0).Text) + 1 Then
                character = ","     'ensure last item processed
            End If
            Select Case (character)
            Case ","
                If hyphenencountered Then
                      hyphenencountered = False     'you're now processing a string "xx-yy" format
                      For x = (daylist.item(daylist.count) + 1) To CInt(strtemp)
                        daylist.Add (x)
                      Next x
                Else
                     daylist.Add (CInt(strtemp))
                End If
                strtemp = ""
            Case "-"
                hyphenencountered = True
                daylist.Add (CInt(strtemp))
                strtemp = ""
            Case Else
                If Not IsNumeric(character) Then
                    'GoTo error_processing   'raise a validation error back to                 user
                    Call MsgBox("Invalid day numbers input", vbOKOnly, GetAppTitle)
                    Exit Sub
                Else
                    strtemp = strtemp + character
                End If
            End Select
        Next y
        
        'loop through all groups selected and
        'create inventory_detail_group only
        Selected = False
        gDB.BeginTrans
        For j = 1 To lstGroup.ListCount - 1 'skip 'All' option
            If lstGroup.Selected(j) = True Or lstGroup.Selected(0) = True Then
                Selected = True
                txtSQL$ = "SELECT tour_date FROM tour WHERE tour_id = " & cmbTour.ItemData(cmbTour.ListIndex) & " AND group_id = " & lstGroup.ItemData(j) & " AND precursor = 1" 'get real date for allotment creation
                rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
                If rcds& <= 0 Then 'if tour date not found
                    reply& = MsgBox("No valid tour date found for group " & lstGroup.List(j) & ".  Please enter tour date manually.", vbOKCancel, GetAppTitle)
                    If reply& = vbCancel Then Exit Sub
                    tDate = fGetDate("Enter Tour Date", "")
                    tDate = Format(tDate, gDateFmt)
                Else
                    tDate = Format(RECSET(0)("tour_date"), gDateFmt)
                End If
                For Each day In daylist
                    txtSQL$ = "INSERT INTO inventory_detail_group (allotment_id, allotment_date, tour_id, group_id, group_allotment, prev_requested) VALUES('" & cmbAllot.List(cmbAllot.ListIndex) & "', '" & Format(DateAdd("d", day - 1, tDate), gDateFmt) & "', " & cmbTour.ItemData(cmbTour.ListIndex) & ", " & lstGroup.ItemData(j) & " ," & txt(2).Text & ",0)"
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                Next day
            End If
        Next j  'go to next group in list
        gDB.CommitTrans
        If Not Selected Then
            Call MsgBox("You have not selected any departure dates.  No data has been saved.", vbOKOnly, GetAppTitle)
        Else
            Call MsgBox("Data successfully saved", vbOKOnly, GetAppTitle)
        End If
     Case 2:     'Close
        Unload Me
        
    End Select
         
End Sub
Private Sub cmbInvPool_Click()
    txtSQL$ = "SELECT DISTINCT 0, allotment_id FROM inventory WHERE inventory_id = " & cmbInvPool.ItemData(cmbInvPool.ListIndex) & " AND allotment_id <> '0'  and allotment_id not like '%-%' ORDER BY allotment_id"
    Call LoadBox(cmbAllot, txtSQL$, 0)
End Sub
Private Sub cmbSeason_Click()
    txtSQL$ = "SELECT DISTINCT tour_id, description FROM tour WHERE season = " & cmbSeason.ItemData(cmbSeason.ListIndex) & "ORDER BY description"
    Call LoadBox(cmbTour, txtSQL$, 0)
    Loading = False
End Sub
Private Sub cmbTour_Click()
    txtSQL$ = "SELECT DISTINCT group_id, group_desc FROM tour WHERE tour_id = " & cmbTour.ItemData(cmbTour.ListIndex) & " AND group_id <> 0 ORDER BY group_id"
    Call LoadBox_wText(lstGroup, txtSQL$, 0, vALL)
End Sub
Private Sub Form_Load()
    Loading = True
    txtSQL$ = "SELECT DISTINCT inventory_id, description FROM inventory WHERE allotment_id = '0' AND inventory_id > 0 ORDER BY description"
    Call LoadBox_wText(cmbInvPool, txtSQL$, 0, "[None]")
    txtSQL$ = "SELECT DISTINCT id, description FROM lookup WHERE type = 'SEASON' AND id > 0"
    Call LoadBox(cmbSeason, txtSQL$, 0)
    Loading = False
    txt(2).enabled = False  'Disable current allotment box
    
    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub txt_Change(Index As Integer)
    flemnu(0).enabled = True
    Select Case Index:
    Case 1:    'modify original allotment
        txt(2).Text = txt(1).Text   'current allotment = original allotment
    End Select
End Sub

