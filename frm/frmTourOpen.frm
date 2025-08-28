VERSION 5.00
Begin VB.Form frmTourOpen 
   Caption         =   "Form1"
   ClientHeight    =   5610
   ClientLeft      =   75
   ClientTop       =   405
   ClientWidth     =   7545
   LinkTopic       =   "Form1"
   ScaleHeight     =   5610
   ScaleWidth      =   7545
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox cmbTour 
      Height          =   315
      Left            =   960
      TabIndex        =   10
      Text            =   "cmbTour"
      Top             =   600
      Width           =   2295
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   6360
      TabIndex        =   9
      Top             =   5160
      Width           =   1095
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Close for Sale"
      Height          =   495
      Index           =   1
      Left            =   3840
      TabIndex        =   8
      Top             =   4440
      Width           =   1335
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Open for Sale"
      Height          =   495
      Index           =   0
      Left            =   2520
      TabIndex        =   7
      Top             =   4440
      Width           =   1215
   End
   Begin VB.ComboBox cmbSeason 
      Height          =   315
      Left            =   960
      TabIndex        =   6
      Text            =   "cmbSeason"
      Top             =   120
      Width           =   2295
   End
   Begin VB.ListBox lstDep 
      Height          =   2535
      Left            =   960
      Style           =   1  'Checkbox
      TabIndex        =   4
      Top             =   1080
      Width           =   2415
   End
   Begin VB.ListBox lstPckg 
      Height          =   2535
      Left            =   4320
      Style           =   1  'Checkbox
      TabIndex        =   3
      Top             =   1080
      Width           =   2415
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000005&
      X1              =   0
      X2              =   7440
      Y1              =   5055
      Y2              =   5055
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000010&
      X1              =   7440
      X2              =   0
      Y1              =   5040
      Y2              =   5040
   End
   Begin VB.Label lbl 
      Caption         =   "Season:"
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   5
      Top             =   120
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "Package:"
      Height          =   255
      Left            =   3480
      TabIndex        =   2
      Top             =   1080
      Width           =   735
   End
   Begin VB.Label lbl 
      Caption         =   "Departure:"
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   1
      Top             =   1080
      Width           =   735
   End
   Begin VB.Label lbl 
      Caption         =   "Tour:"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   600
      Width           =   735
   End
End
Attribute VB_Name = "frmTourOpen"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim txtSQL$

Private Sub cmbSeason_Click()

    'populate tour box with all tours for this season
    txtSQL$ = "SELECT DISTINCT tour_id, description FROM tour WHERE season = " & cmbSeason.ItemData(cmbSeason.ListIndex)
    Call LoadBox(cmbTour, txtSQL$, 0)
    
End Sub

Private Sub cmbTour_Click()

    'populate lstdep with all groups for this tour
    txtSQL$ = "SELECT DISTINCT group_id, group_desc FROM tour WHERE tour_id = " & cmbTour.ItemData(cmbTour.ListIndex) & " AND group_id > 0"
    Call LoadBox_wText(lstDep, txtSQL$, 0, vALL)

    'populate lstpckg with all packages for this tour
    txtSQL$ = "SELECT DISTINCT package_id, pckg_description FROM tour WHERE tour_id = " & cmbTour.ItemData(cmbTour.ListIndex) & " AND group_id > 0"
    Call LoadBox_wText(lstPckg, txtSQL$, 0, vALL)
    
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub cmdMain_Click(Index As Integer)

    Select Case Index:
    'set a variable in the case statement to set status
    'to on or off and then can loop through all items
    'in the same way.
    Case 0: 'Open for Sale
        gDB.BeginTrans
        'set tour.status to 'on sale' by departure!!
        txtSQL$ = "UPDATE tour SET status = 1 WHERE tour_id ="" AND group_id = "
        If ATTEMPT(0, TRANSACTION, txtSQL$, True) < 0 Then
            gDB.RollbackTrans
            Call MsgBox("Status change on Tour unsuccessful. Process Terminated without updating.", vbOKOnly + vbCritical, GetAppTitle)
            Exit Sub
        End If
        'Loop through all packages
            'loop through all departures(package_price)
            'where departures are within tour range.
                'set status on each departure
        'loop through all inventory_detail_group
        'where tour is 'on sale'
            '**(maybe create a stored procedure whereby
            '**the procedure creates sums of
            '**inventory_detail_group.confirmed_allotment
            '**and stores them in inventory_detail and sets all
            '**inventory_detail to on sale.)
            'loop through all inventory_detail and
            'set all original and current allotment to
            'inv_det_group.confirmed_allotment by summing
            'all inv_det_groups for allotment_id and
            'tour.status = onsale
        gDB.CommitTrans
        
    Case 1: 'Close for Sale
        gDB.BeginTrans
        'set tour.status to 'on sale'
        txtSQL$ = "UPDATE tour SET status = 1 WHERE tour_id ="
        If ATTEMPT(0, TRANSACTION, txtSQL$, True) < 0 Then
            gDB.RollbackTrans
            Call MsgBox("Status change on Tour unsuccessful. Process Terminated without updating.", vbOKOnly + vbCritical, GetAppTitle)
            Exit Sub
        End If
        'Loop through all packages
            'loop through all departures(package_price)
            'where departures are within tour range.
                'set status on each departure
        'loop through all inventory_detail_group
        'where tour is 'on sale' and sum by allot_date
            '**(maybe create a stored procedure whereby
            '**the procedure creates sums of
            '**inventory_detail_group.confirmed_allotment
            '**and stores them in inventory_detail and sets all
            '**inventory_detail to on sale.)
            'loop through all inventory_detail and
            'set all original and current allotment to
            'inv_det_group.confirmed_allotment by summing
            'all inv_det_groups for allotment_id and
            'tour.status = onsale
            'this will effectively delete any items no
            'longer on sale.
            'need to confirm that the new current allotment
            'is not less than allotment_sold.
        gDB.CommitTrans
        
    End Select
End Sub

Private Sub Form_Load()
    
    txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'season' AND id > 0 ORDER BY id"
    Call LoadBox(cmbSeason, txtSQL$, 0)
    Call ChooseItem(cmbSeason, 0)
    
End Sub
