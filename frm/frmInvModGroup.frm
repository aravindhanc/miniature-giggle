VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomctl.ocx"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmInvModGroup 
   Caption         =   "Modify Group Inventory"
   ClientHeight    =   6285
   ClientLeft      =   75
   ClientTop       =   405
   ClientWidth     =   7470
   LinkTopic       =   "Form1"
   ScaleHeight     =   6285
   ScaleWidth      =   7470
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   5655
      Index           =   0
      Left            =   240
      TabIndex        =   1
      Top             =   480
      Width           =   6975
      Begin VB.CommandButton cmdMain 
         Caption         =   "List"
         Height          =   375
         Left            =   6360
         TabIndex        =   13
         Top             =   240
         Width           =   495
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid grdGroup 
         Height          =   4095
         Left            =   120
         TabIndex        =   8
         Top             =   1440
         Width           =   6735
         _ExtentX        =   11880
         _ExtentY        =   7223
         _Version        =   393216
         Cols            =   10
         _NumberOfBands  =   1
         _Band(0).Cols   =   10
      End
      Begin VB.ComboBox cmbSeason 
         Height          =   315
         Left            =   1200
         TabIndex        =   4
         Text            =   "cmbSeason"
         Top             =   240
         Width           =   1335
      End
      Begin VB.ListBox lstGroup 
         Height          =   960
         Left            =   3360
         Style           =   1  'Checkbox
         TabIndex        =   3
         Top             =   240
         Width           =   2895
      End
      Begin VB.ComboBox cmbTour 
         Height          =   315
         Left            =   1200
         TabIndex        =   2
         Text            =   "cmbTour"
         Top             =   600
         Width           =   1335
      End
      Begin VB.Label lbl 
         Caption         =   "Groups:"
         Height          =   255
         Index           =   2
         Left            =   2760
         TabIndex        =   7
         Top             =   240
         Width           =   855
      End
      Begin VB.Label lbl 
         Caption         =   "Tour:"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   6
         Top             =   600
         Width           =   975
      End
      Begin VB.Label lbl 
         Caption         =   "Season:"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   5
         Top             =   240
         Width           =   855
      End
   End
   Begin MSComctlLib.TabStrip TabStrip1 
      Height          =   6135
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   7215
      _ExtentX        =   12726
      _ExtentY        =   10821
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   2
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "By Tour"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "By Batch No."
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin VB.Frame Frame1 
      Height          =   5655
      Index           =   1
      Left            =   240
      TabIndex        =   9
      Top             =   480
      Width           =   6975
      Begin VB.ComboBox cmbBatch 
         Height          =   315
         Left            =   1200
         TabIndex        =   11
         Text            =   "cmbBatch"
         Top             =   240
         Width           =   1815
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid grdBatch 
         Height          =   4815
         Left            =   120
         TabIndex        =   10
         Top             =   720
         Width           =   6735
         _ExtentX        =   11880
         _ExtentY        =   8493
         _Version        =   393216
         Cols            =   10
         _NumberOfBands  =   1
         _Band(0).Cols   =   10
      End
      Begin VB.Label lbl 
         Caption         =   "Batch No:"
         Height          =   255
         Index           =   3
         Left            =   240
         TabIndex        =   12
         Top             =   240
         Width           =   855
      End
   End
End
Attribute VB_Name = "frmInvModGroup"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim txtSQL$

Private Sub cmbBatch_Click()
Dim clp$

    txtSQL$ = "SELECT DISTINCT 0, allotment_id, allotment_date, description, group_desc, group_allotment, confirmed_allotment, group_waitlist, prev_requested, confirmed FROM inventory_detail_group, tour WHERE inventory_detail_group.tour_id = tour.tour_id AND inventory_detail_group.group_id = tour.group_id AND batch_no = " & cmbBatch.list(cmbBatch.ListIndex)
    clp$ = "ID" & vbTab & "Date" & vbTab & "Tour" & vbTab & "Group" & vbTab & "Group Allot" & vbTab & "Confirmed" & vbTab & "Waitlist" & vbTab & "Prev Req" & vbTab & "Status"
    Call LoadHGrid(grdBatch, txtSQL$, clp$)

End Sub

Private Sub cmbSeason_Click()
        
        cmbTour.clear
        txtSQL$ = "SELECT DISTINCT tour_id, description FROM tour WHERE season = " & cmbSeason.ItemData(cmbSeason.ListIndex)
        Call LoadBox(cmbTour, txtSQL$, 0)
        
End Sub

Private Sub cmbTour_Click()

    lstGroup.clear
    txtSQL$ = "SELECT DISTINCT group_id, group_desc FROM tour WHERE tour_id = " & cmbTour.ItemData(cmbTour.ListIndex) & " AND group_id > 0"
    Call LoadBox_wText(lstGroup, txtSQL$, 0, "[All]")
    
End Sub

Private Sub cmdMain_Click()
'build grdGroup
Dim clp$
Dim list As String
Dim i As Integer

    list = ""
    For i = 0 To lstGroup.ListCount - 1
        If lstGroup.Selected(i) = True Then
            list = list & lstGroup.ItemData(i) & ", "
        End If
    Next i
    list = Mid(list, 1, Len(list) - 2)
    
    txtSQL$ = "SELECT  DISTINCT 0, allotment_id, allotment_date, description, group_desc, group_allotment, confirmed_allotment, group_waitlist, prev_requested, confirmed FROM inventory_detail_group, tour WHERE inventory_detail_group.tour_id = tour.tour_id AND inventory_detail_group.group_id = tour.group_id AND inventory_detail_group.tour_id = " & cmbTour.ItemData(cmbTour.ListIndex) & " AND inventory_detail_group.group_id IN (" & list & ")"
    clp$ = "ID" & vbTab & "Date" & vbTab & "Tour" & vbTab & "Group" & vbTab & "Group Allot" & vbTab & "Confirmed" & vbTab & "Waitlist" & vbTab & "Prev Req" & vbTab & "Status"
    Call LoadHGrid(grdGroup, txtSQL$, clp$)

End Sub

Private Sub Form_Load()
    
    
    grdBatch.Cols = 10
    grdBatch.ColWidth(0) = 50
    
    grdGroup.Cols = 10
    grdGroup.ColWidth(0) = 50
    
    cmbSeason.clear
    txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'SEASON' AND id > 0"
    Call LoadBox(cmbSeason, txtSQL$, 0)
    
    cmbBatch.clear
    txtSQL$ = "SELECT DISTINCT 0, batch_no FROM inventory_detail_group"
    Call LoadBox(cmbBatch, txtSQL$, 0)

End Sub

Private Sub TabStrip1_Click()

    Frame1(TabStrip1.SelectedItem.Index - 1).ZOrder 0
End Sub
