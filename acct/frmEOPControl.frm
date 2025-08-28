VERSION 5.00
Begin VB.Form frmEOPControl 
   Caption         =   "Open/Close Months"
   ClientHeight    =   5055
   ClientLeft      =   5640
   ClientTop       =   3360
   ClientWidth     =   5520
   LinkTopic       =   "Form1"
   ScaleHeight     =   5055
   ScaleWidth      =   5520
   Begin VB.Frame Frame3 
      Caption         =   "Single Reservations"
      Height          =   1095
      Left            =   120
      TabIndex        =   9
      Top             =   2400
      Width           =   5175
      Begin VB.CommandButton cmdCloseRes 
         Caption         =   "Close Reservation"
         Enabled         =   0   'False
         Height          =   495
         Left            =   2880
         TabIndex        =   11
         Top             =   360
         Width           =   2055
      End
      Begin VB.CommandButton cmdOpenRes 
         Caption         =   "Open Reservation"
         Enabled         =   0   'False
         Height          =   495
         Left            =   240
         TabIndex        =   10
         Top             =   360
         Width           =   2055
      End
   End
   Begin VB.Frame Frame2 
      Height          =   1455
      Left            =   2760
      TabIndex        =   8
      Top             =   720
      Width           =   2535
      Begin VB.CommandButton cmd 
         Caption         =   "Open Reservation Month"
         Enabled         =   0   'False
         Height          =   495
         Index           =   2
         Left            =   240
         TabIndex        =   2
         Top             =   240
         Width           =   2055
      End
      Begin VB.CommandButton cmd 
         Caption         =   "Close Reservation Month"
         Enabled         =   0   'False
         Height          =   495
         Index           =   3
         Left            =   240
         TabIndex        =   3
         Top             =   840
         Width           =   2055
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1455
      Left            =   120
      TabIndex        =   7
      Top             =   720
      Width           =   2535
      Begin VB.CommandButton cmd 
         Caption         =   "Open Accounting Month"
         Enabled         =   0   'False
         Height          =   495
         Index           =   0
         Left            =   240
         TabIndex        =   0
         Top             =   240
         Width           =   2055
      End
      Begin VB.CommandButton cmd 
         Caption         =   "Close Accounting Month"
         Enabled         =   0   'False
         Height          =   495
         Index           =   1
         Left            =   240
         TabIndex        =   1
         Top             =   840
         Width           =   2055
      End
   End
   Begin VB.CommandButton cmd 
      Caption         =   "Exit"
      Default         =   -1  'True
      Enabled         =   0   'False
      Height          =   375
      Index           =   4
      Left            =   2160
      TabIndex        =   4
      Top             =   4320
      Width           =   1095
   End
   Begin VB.Label lblOpenRes 
      ForeColor       =   &H000000FF&
      Height          =   615
      Left            =   120
      TabIndex        =   12
      Top             =   3600
      Width           =   5175
   End
   Begin VB.Label lbl1 
      Caption         =   "Last month closed:"
      Height          =   255
      Left            =   600
      TabIndex        =   6
      Top             =   240
      Width           =   1335
   End
   Begin VB.Label lblMonth 
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   2160
      TabIndex        =   5
      Top             =   240
      Width           =   2535
   End
End
Attribute VB_Name = "frmEOPControl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' APP-316 KT 29/8/14 - Accounts to be able to Open a particular Res# only when month is closed

Dim bFormLoaded As Boolean
Dim txtSQL As String


Private Sub cmd_Click(Index As Integer)

    Select Case Index
    
    Case 0:     'Open Month(Accounting)
        LoadVBForm frmEOPClose
        frmEOPClose.Tag = "O"   'Open
        frmEOPClose.Show vbModal
        Call refresh_balance_month
    
    Case 1:     'Close Month(Accounting)
        LoadVBForm frmEOPClose
        frmEOPClose.Caption = "Month " & frmEOPClose.Caption
        frmEOPClose.Tag = "M"
        frmEOPClose.Top = Me.Top
        frmEOPClose.Show vbModal
        Call refresh_balance_month
    
    Case 2:     'Open Month(Reservations)
        LoadVBForm frmCloseRes
        frmCloseRes.Caption = "Select Reservation Month To OPEN from"
        frmCloseRes.lbl(3).Caption = "Select Date to OPEN Reservations from :"
        frmCloseRes.Tag = "O"
        frmCloseRes.Show vbModal
        Call refresh_balance_month
    
    Case 3:     'Close Month(Reservations)
        LoadVBForm frmCloseRes
        frmCloseRes.Caption = "Select Reservation Month To CLOSE to"
        frmCloseRes.lbl(3).Caption = "Select Date to CLOSE Reservations to :"
        frmCloseRes.Tag = "C"
        frmCloseRes.Show vbModal
        Call refresh_balance_month

    Case 4:     'Close
        Unload Me
        
    End Select
    
End Sub

Private Sub refresh_balance_month()


    txtSQL = "SELECT fiscal_year, month FROM balance WHERE company_code = 1 AND account_number = 'FISCAL' ORDER BY fiscal_year DESC, month DESC"
    If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
        lblMonth.Caption = MonthName(RECSET(0)("month")) & " " & RECSET(0)("fiscal_year")
    End If
  
End Sub

Private Sub cmdCloseRes_Click()

    frmEOPCloseRes.Show vbModal
        
End Sub

Private Sub cmdOpenRes_Click()

    frmEOPOpenRes.Show vbModal
    
End Sub

Private Sub Form_Activate()

    If bFormLoaded = False Then
        ' APP-316 KT 29/8/14 - Accounts to be able to Open a particular Res# only when month is closed
        lblOpenRes.Caption = "Checking if there are any open reservations, please wait ..."
        Me.Refresh
        DoEvents
        ReDim arrOpenReservations(0)
        ' Check if any bookings have been forcefully opened
        txtSQL = "select trip_id from trip_header (nolock) where isnull(ForceBookingOpen,0) <> 0 "
        If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
            RECSET(0).MoveFirst
            Do Until RECSET(0).EOF
                arrOpenReservations(UBound(arrOpenReservations)) = RECSET(0)("trip_id")
                ReDim Preserve arrOpenReservations(UBound(arrOpenReservations) + 1)
                RECSET(0).MoveNext
            Loop
'            If RECSET(0).RecordCount > 0 Then
'                lblOpenRes.Caption = "Warning! There are " & RECSET(0).RecordCount & " reservation(s) open. Click the close reservations button to view and close those reservations."
'            Else
'                lblOpenRes.Caption = ""
'            End If
'        Else
'            lblOpenRes.Caption = ""
        End If
        bFormLoaded = True
        cmd(0).enabled = True
        cmd(1).enabled = True
        cmd(2).enabled = True
        cmd(3).enabled = True
        cmd(4).enabled = True
        cmdOpenRes.enabled = True
        cmdCloseRes.enabled = True
    End If
    
    If arrOpenReservations(0) > 0 Then
        lblOpenRes.Caption = "Warning! There are " & UBound(arrOpenReservations) & " reservation(s) open. Click the close reservations button to view and close those reservations."
    Else
        lblOpenRes.Caption = ""
    End If
    
    
End Sub



Private Sub Form_Load()

    Call refresh_balance_month
    bFormLoaded = False
    
End Sub
