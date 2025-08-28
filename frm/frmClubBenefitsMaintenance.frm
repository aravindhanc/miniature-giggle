VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form frmClubBenefitsMaintenance 
   Caption         =   "Club Benefits Maintenance"
   ClientHeight    =   9600
   ClientLeft      =   225
   ClientTop       =   855
   ClientWidth     =   13845
   LinkTopic       =   "Form1"
   ScaleHeight     =   9600
   ScaleWidth      =   13845
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnClose 
      Caption         =   "Close"
      Height          =   375
      Left            =   12600
      TabIndex        =   8
      Top             =   240
      Width           =   1095
   End
   Begin VB.CommandButton btnAdd 
      Caption         =   "Add ..."
      Height          =   375
      Left            =   9000
      TabIndex        =   7
      Top             =   240
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Caption         =   "Filter Documents"
      Height          =   615
      Left            =   240
      TabIndex        =   3
      Top             =   0
      Width           =   3015
      Begin VB.OptionButton optFilterOpenClosedAll 
         Caption         =   "All"
         Height          =   255
         Index           =   2
         Left            =   2280
         TabIndex        =   6
         Top             =   240
         Width           =   615
      End
      Begin VB.OptionButton optFilterOpenClosedAll 
         Caption         =   "Open"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   5
         Top             =   240
         Value           =   -1  'True
         Width           =   855
      End
      Begin VB.OptionButton optFilterOpenClosedAll 
         Caption         =   "Closed"
         Height          =   255
         Index           =   1
         Left            =   1200
         TabIndex        =   4
         Top             =   240
         Width           =   1095
      End
   End
   Begin VB.CommandButton btnDelete 
      Caption         =   "Delete"
      Height          =   375
      Left            =   10200
      TabIndex        =   2
      Top             =   240
      Width           =   1095
   End
   Begin VB.CommandButton btnModify 
      Caption         =   "Modify ..."
      Height          =   375
      Left            =   11400
      TabIndex        =   1
      Top             =   240
      Width           =   1095
   End
   Begin MSComctlLib.ListView lstBenefit 
      Height          =   8415
      Left            =   240
      TabIndex        =   0
      Top             =   840
      Width           =   13455
      _ExtentX        =   23733
      _ExtentY        =   14843
      View            =   3
      LabelWrap       =   -1  'True
      HideSelection   =   0   'False
      AllowReorder    =   -1  'True
      FullRowSelect   =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      NumItems        =   0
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
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu optmnu 
         Caption         =   "&Add"
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Delete"
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Modify"
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmClubBenefitsMaintenance"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading             As Boolean
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long
' kt-mod APP-5177 2017-06-28 Club Benefits - Odyssey Admin Maintenance Screen

Private Sub btnsel_Click()
    Call flemnu_Click(0)
End Sub



Private Sub btnAdd_Click()

    If prvModify Then Call optmnu_Click(0)
    
End Sub

Private Sub btnClose_Click()

    Unload Me
    
End Sub

Private Sub btnDelete_Click()

Dim txtSQL$

Dim iB   As Integer

    If MsgBox("Are you sure you want to DELETE this record", vbYesNo, GetAppTitle) = vbNo Then Exit Sub
    
    txtSQL$ = "DELETE FROM CMO_ClubTierLevelBenefits WHERE ID = " & Trim(lstBenefit.ListItems(lstBenefit.SelectedItem.Index).subItems(1))
    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
        iB = MsgBox("Record could not be deleted", vbCritical, GetAppTitle)
    End If
    
    Call loadBenefits
    
End Sub

Private Sub btnModify_Click()

    If prvModify Then Call optmnu_Click(2)
    
End Sub

Private Sub flemnu_Click(Index As Integer)
    Unload Me
End Sub

Private Sub Form_Activate()

    On Error Resume Next
    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If
    prvModify = True
    
    Me.optmnu(0).enabled = prvModify
    Me.optmnu(1).enabled = prvDelete
    Me.optmnu(2).enabled = prvModify
    
    Call loadBenefits
    
End Sub

Private Sub Form_Load()

    lstBenefit.ColumnHeaders.Add , , "", 0
    lstBenefit.ColumnHeaders.Add , , "ID", 0 ' ID
    lstBenefit.ColumnHeaders.Add , , "Contract #", 1000
    lstBenefit.ColumnHeaders.Add , , "Contract Desc", 4000
    lstBenefit.ColumnHeaders.Add , , "Tier Level", 1000
    lstBenefit.ColumnHeaders.Add , , "Benefit Type", 1000
    lstBenefit.ColumnHeaders.Add , , "Selection Type", 1000
    lstBenefit.ColumnHeaders.Add , , "Customer Market", 1500
    lstBenefit.ColumnHeaders.Add , , "Brand", 1500
    lstBenefit.ColumnHeaders.Add , , "Package Type", 1500
    lstBenefit.ColumnHeaders.Add , , "Tour Market", 1500
    lstBenefit.ColumnHeaders.Add , , "Tour Class", 1500
    lstBenefit.ColumnHeaders.Add , , "Tour Min Days", 1000
    lstBenefit.ColumnHeaders.Add , , "Book Date From", 1300
    lstBenefit.ColumnHeaders.Add , , "Book Date To", 1300
    lstBenefit.ColumnHeaders.Add , , "Dept Date From", 1300
    lstBenefit.ColumnHeaders.Add , , "Dept Date To", 1300
    
    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub



Private Sub lstBenefit_BeforeLabelEdit(Cancel As Integer)
    Cancel = True
End Sub

Private Sub lstBenefit_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)

    lstBenefit.Sorted = True        'Use default sorting to sort the
    lstBenefit.SortKey = 0          'items in the list
    lstBenefit.SortKey = ColumnHeader.SubItemIndex
    If lstBenefit.SortOrder = lvwAscending Then
        lstBenefit.SortOrder = lvwDescending
    Else
        lstBenefit.SortOrder = lvwAscending
    End If
        
End Sub
Private Sub lstBenefit_DblClick()
    If prvModify Then Call optmnu_Click(2)
End Sub

Private Sub lstBenefit_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
    If Button = vbRightButton Then
        PopupMenu mnu(1)
    End If
End Sub

Private Sub optFilterOpenClosedAll_Click(Index As Integer)

    loadBenefits
    
End Sub

Private Sub optmnu_Click(Index As Integer)
Dim txtSQL$
    
    Select Case Index
    Case 0:     'Add
        gMODIFY = True
        gCHANGE = True
        
        LoadVBForm frmClubBenefitsModify
        frmClubBenefitsModify.Tag = 0
        
        frmClubBenefitsModify.Show vbModal
        
        loadBenefits
        
    Case 1:     'Delete
        If lstBenefit.SelectedItem Is Nothing Then Exit Sub
        
        gCHANGE = False
        gMODIFY = True
        frmClubBenefitsModify.Tag = lstBenefit.ListItems(lstBenefit.SelectedItem.Index).subItems(1)
        frmClubBenefitsModify.Show vbModal
        
        Call loadBenefits
        
    Case 2:     'Modify
        If lstBenefit.SelectedItem Is Nothing Then Exit Sub
        
        gMODIFY = True
        gCHANGE = False
        frmClubBenefitsModify.Tag = lstBenefit.ListItems(lstBenefit.SelectedItem.Index).subItems(1)
        LoadVBForm frmClubBenefitsModify
        
        frmClubBenefitsModify.Show vbModal
        If gCHANGE Then
            Call loadBenefits
        End If
    End Select
    gCHANGE = False
    
End Sub
Private Sub loadBenefits()
Dim txtSQL$

    lstBenefit.ListItems.clear
    lstBenefit.Sorted = True        'Use default sorting to sort the
    lstBenefit.SortKey = 0

    txtSQL$ = "SELECT  cmo.ID, cmo.ContractId, con.description, cmo.TierLevel, cmo.BenefitType, cmo.SelectionType, customerMarket = CASE cmo.CustomerMarketId WHEN '0' Then 'All' WHEN NULL Then 'All' ELSE cmo.CustomerMarketId END "
    txtSQL$ = txtSQL$ & ", brand = CASE cmo.brandID WHEN '0' Then 'All' WHEN NULL Then 'All' ELSE cmo.brandID END "
    txtSQL$ = txtSQL$ & ", PackageType = CASE cmo.PackageType WHEN '0' Then 'All' WHEN NULL Then 'All' ELSE cmo.PackageType END "
    txtSQL$ = txtSQL$ & ", TourMarket = CASE cmo.TourMarketID WHEN '0' Then 'All' WHEN NULL Then 'All' ELSE cmo.TourMarketID END "
    txtSQL$ = txtSQL$ & ", TourClass = CASE cmo.TourClassificationId WHEN '0' Then 'All' WHEN NULL Then 'All' ELSE cmo.TourClassificationId END "
    txtSQL$ = txtSQL$ & ", cmo.TourMinDays, cmo.BookStartDate, cmo.BookEndDate, cmo.DepartureStartDate, cmo.DepartureEndDate FROM dbo.CMO_ClubTierLevelBenefits cmo join contract con on cmo.contractid = con.contract_id "
    If optFilterOpenClosedAll(0).Value Then '*** Show Open
        txtSQL$ = txtSQL$ & " WHERE getdate() < cmo.DepartureEndDate "
    ElseIf optFilterOpenClosedAll(1).Value Then '*** Show Closed
        txtSQL$ = txtSQL$ & " WHERE getdate() >= cmo.DepartureEndDate "
    End If
    txtSQL$ = txtSQL$ & " ORDER BY cmo.ContractId, cmo.TierLevel, cmo.BenefitType, cmo.SelectionType, customerMarket, brand, PackageType, TourMarket, TourClass, cmo.BookStartDate, cmo.BookEndDate, cmo.DepartureStartDate, cmo.DepartureEndDate"

    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        Do Until RECSET(0).EOF
            lstBenefit.ListItems.Add ', RECSET(0)("ContractId") & "-" & RECSET(0)("TierLevel") & "-" & RECSET(0)("BenefitType") & "-" & RECSET(0)("SelectionType")
            lstBenefit.ListItems(lstBenefit.ListItems.count).subItems(1) = RECSET(0)("Id")
            lstBenefit.ListItems(lstBenefit.ListItems.count).subItems(2) = RECSET(0)("ContractId")
            lstBenefit.ListItems(lstBenefit.ListItems.count).subItems(3) = RECSET(0)("description")
            lstBenefit.ListItems(lstBenefit.ListItems.count).subItems(4) = RECSET(0)("TierLevel")
            lstBenefit.ListItems(lstBenefit.ListItems.count).subItems(5) = RECSET(0)("BenefitType")
            lstBenefit.ListItems(lstBenefit.ListItems.count).subItems(6) = RECSET(0)("SelectionType")
            lstBenefit.ListItems(lstBenefit.ListItems.count).subItems(7) = RECSET(0)("customerMarket")
            lstBenefit.ListItems(lstBenefit.ListItems.count).subItems(8) = RECSET(0)("brand")
            lstBenefit.ListItems(lstBenefit.ListItems.count).subItems(9) = RECSET(0)("PackageType")
            lstBenefit.ListItems(lstBenefit.ListItems.count).subItems(10) = RECSET(0)("TourMarket")
            lstBenefit.ListItems(lstBenefit.ListItems.count).subItems(11) = RECSET(0)("TourClass")
            lstBenefit.ListItems(lstBenefit.ListItems.count).subItems(12) = RECSET(0)("TourMinDays")
            lstBenefit.ListItems(lstBenefit.ListItems.count).subItems(13) = RECSET(0)("BookStartDate")
            lstBenefit.ListItems(lstBenefit.ListItems.count).subItems(14) = RECSET(0)("BookEndDate")
            lstBenefit.ListItems(lstBenefit.ListItems.count).subItems(15) = RECSET(0)("DepartureStartDate")
            lstBenefit.ListItems(lstBenefit.ListItems.count).subItems(16) = RECSET(0)("DepartureEndDate")
            RECSET(0).MoveNext
        Loop
    End If
    
End Sub


