VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmAddContractCost 
   BackColor       =   &H80000004&
   Caption         =   "Supplier Contract "
   ClientHeight    =   6465
   ClientLeft      =   60
   ClientTop       =   630
   ClientWidth     =   10230
   Icon            =   "frmAddContractCost.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6465
   ScaleWidth      =   10230
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   510
      Left            =   0
      ScaleHeight     =   510
      ScaleWidth      =   10230
      TabIndex        =   19
      Top             =   5955
      Width           =   10230
      Begin VB.CommandButton btnsel 
         Caption         =   "Help"
         Height          =   312
         Index           =   1
         Left            =   120
         Style           =   1  'Graphical
         TabIndex        =   22
         Top             =   90
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "Cancel"
         Height          =   312
         Index           =   2
         Left            =   8760
         Style           =   1  'Graphical
         TabIndex        =   21
         Top             =   90
         Width           =   1215
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "Save"
         Height          =   312
         Index           =   0
         Left            =   6720
         Style           =   1  'Graphical
         TabIndex        =   20
         Top             =   120
         Width           =   1215
      End
   End
   Begin VB.ListBox lstSup 
      Height          =   1230
      Left            =   120
      TabIndex        =   1
      Top             =   360
      Width           =   4695
   End
   Begin VB.TextBox txtItem 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   1
      Left            =   6960
      TabIndex        =   10
      Text            =   "99"
      Top             =   1320
      Width           =   375
   End
   Begin VB.TextBox txtItem 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   0
      Left            =   6480
      TabIndex        =   9
      Text            =   "1"
      Top             =   1320
      Width           =   375
   End
   Begin VB.TextBox txtItem 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   3
      Left            =   9720
      TabIndex        =   12
      Text            =   "0"
      Top             =   1320
      Width           =   375
   End
   Begin VB.ListBox lstSeason 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00C00000&
      Height          =   3765
      Left            =   120
      TabIndex        =   14
      Top             =   1920
      Width           =   1095
   End
   Begin VB.ComboBox cmbGuest 
      Height          =   315
      Left            =   6480
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   240
      Width           =   3615
   End
   Begin VB.ComboBox cmbRoom 
      Height          =   315
      Left            =   6480
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   600
      Width           =   3615
   End
   Begin VB.ComboBox cmbBoard 
      Height          =   315
      Left            =   6480
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   960
      Width           =   3615
   End
   Begin MSFlexGridLib.MSFlexGrid grdDate 
      Height          =   2025
      Left            =   1320
      TabIndex        =   16
      Top             =   1920
      Width           =   8775
      _ExtentX        =   15478
      _ExtentY        =   3572
      _Version        =   393216
      WordWrap        =   -1  'True
      AllowUserResizing=   3
   End
   Begin MSFlexGridLib.MSFlexGrid grdCost 
      Height          =   1635
      Left            =   1320
      TabIndex        =   17
      Top             =   4200
      Width           =   8775
      _ExtentX        =   15478
      _ExtentY        =   2884
      _Version        =   393216
      WordWrap        =   -1  'True
      AllowUserResizing=   3
   End
   Begin VB.Label lbl 
      Caption         =   "Costing Components:"
      Height          =   255
      Index           =   8
      Left            =   1320
      TabIndex        =   18
      Top             =   3960
      Width           =   1575
   End
   Begin VB.Label lbl 
      Caption         =   "Suppliers:"
      Height          =   255
      Index           =   6
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Min/Max:"
      Height          =   255
      Index           =   4
      Left            =   5160
      TabIndex        =   8
      Top             =   1320
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Max Child Age:"
      Height          =   255
      Index           =   7
      Left            =   8520
      TabIndex        =   11
      Top             =   1320
      Width           =   1095
   End
   Begin VB.Label lbl 
      Caption         =   "Seasons:"
      Height          =   255
      Index           =   5
      Left            =   120
      TabIndex        =   13
      Top             =   1680
      Width           =   1095
   End
   Begin VB.Label lbl 
      Caption         =   "Date Ranges:"
      Height          =   255
      Index           =   3
      Left            =   1320
      TabIndex        =   15
      Top             =   1680
      Width           =   1575
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Guest Configuration:"
      Height          =   255
      Index           =   0
      Left            =   4920
      TabIndex        =   2
      Top             =   240
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Category &1:"
      Height          =   255
      Index           =   1
      Left            =   5160
      TabIndex        =   4
      Top             =   600
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Category &2:"
      Height          =   255
      Index           =   2
      Left            =   5160
      TabIndex        =   6
      Top             =   960
      Width           =   1215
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
      Caption         =   "S&uppliers"
      Index           =   1
      Begin VB.Menu supmnu 
         Caption         =   "&Add Supplier ..."
         Index           =   0
      End
      Begin VB.Menu supmnu 
         Caption         =   "&Remove Supplier"
         Index           =   1
      End
      Begin VB.Menu supmnu 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu supmnu 
         Caption         =   "&Tag Supplier as Required"
         Index           =   3
      End
      Begin VB.Menu supmnu 
         Caption         =   "&Un-Tag Supplier as Required"
         Index           =   4
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Seasons"
      Index           =   2
      Begin VB.Menu seamnu 
         Caption         =   "&Add Season"
         Index           =   0
      End
      Begin VB.Menu seamnu 
         Caption         =   "&Remove Season"
         Index           =   1
      End
      Begin VB.Menu seamnu 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu seamnu 
         Caption         =   "&Copy Seasons ..."
         Index           =   3
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Dates"
      Index           =   3
      Begin VB.Menu datmnu 
         Caption         =   "&Add Date Range..."
         Index           =   0
      End
      Begin VB.Menu datmnu 
         Caption         =   "&Remove Date Range"
         Index           =   1
      End
      Begin VB.Menu datmnu 
         Caption         =   "&Modify Date Range ..."
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Costing"
      Index           =   4
      Begin VB.Menu commnu 
         Caption         =   "&Add Cost Component ..."
         Index           =   0
      End
      Begin VB.Menu commnu 
         Caption         =   "&Remove Cost Component"
         Index           =   1
      End
      Begin VB.Menu commnu 
         Caption         =   "&Modify Cost Component ..."
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmAddContractCost"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Integer
Dim Nseason As Integer
Dim suptype As Integer
Dim clp$
Dim clp1$
Dim Callfrm As Form


Private Type dateType
    counter As Integer
    begDate As Date
    endDate As Date
    consecutive As Byte
    days_def As String
    wkend_def As String
    voucher As Integer
    pool As String
    comments As String
    comments2 As String
    free As String
    share_type As Integer
End Type

Private Type compType
    counter As Integer
    price_desc As Integer
    cost_str As String
    quantity As Integer
    actual_flag As Integer
    cost As Currency
    wkend_cost As Currency
    rate_type As Integer
    Duration As String
    tax As Currency
    GST_net As Currency
    wkend_tax As Currency
    wkend_GST As Currency
End Type

Private Type seasonType
    comp_id() As compType
    date_id() As dateType
    new_season As Integer
End Type

Private season_id() As seasonType

' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub btnsel_Click(Index As Integer)
    flemnu_Click (Index)
End Sub
Private Sub cmbBoard_Click()
    If Loading Then Exit Sub
    btnSel(0).enabled = True
    flemnu(0).enabled = True
End Sub
Private Sub cmbGuest_Click()
    If Loading Then Exit Sub
    btnSel(0).enabled = True
    flemnu(0).enabled = True
End Sub
Private Sub cmbRoom_Click()
    If Loading Then Exit Sub
    btnSel(0).enabled = True
    flemnu(0).enabled = True
End Sub

Private Sub commnu_Click(Index As Integer)
Dim txtSQL$
Dim dbl         As Double
Dim begDate     As Date
Dim endDate     As Date
Dim i           As Integer
Dim j           As Integer
Dim k           As Integer
Dim l           As Integer

    Select Case Index
    Case 0:     'Add Component
        If lstSeason.ListIndex < 0 Then Exit Sub
        
        gCHANGEITEM = False
        gDETAILMOD = False
        i = lstSeason.ListIndex + 1
        If UBound(season_id(i).date_id) <= 0 Then
            Call MsgBox("You must first enter a date range.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        LoadVBForm frmAddContractCost1
        frmAddContractCost1.Caption = "Add " & frmAddContractCost1.Caption & " [" & lstSeason.List(lstSeason.ListIndex) & "]"
        frmAddContractCost1.Tag = suptype
        frmAddContractCost1.Show vbModal
        
        If gCHANGEITEM Then
            j = UBound(season_id(i).comp_id) + 1
            ReDim Preserve season_id(i).comp_id(j)
            season_id(i).comp_id(j).counter = j
            season_id(i).comp_id(j).price_desc = frmAddContractCost1.cmbDesc.ItemData(frmAddContractCost1.cmbDesc.ListIndex)
            season_id(i).comp_id(j).cost_str = frmAddContractCost1.cmbDesc.Text
            season_id(i).comp_id(j).quantity = Val(frmAddContractCost1.txtItem(0).Text)
            season_id(i).comp_id(j).rate_type = frmAddContractCost1.cmbRate.ListIndex + 1
            If suptype = 5 And frmAddContractCost1.cmbRate.ListIndex = 1 Then
                season_id(i).comp_id(j).Duration = Val(frmAddContractCost1.txtItem(11).Text)
            Else
                season_id(i).comp_id(j).Duration = ""
            End If
            
            season_id(i).comp_id(j).actual_flag = IIf(frmAddContractCost1.chkActual.Value = 1, 1, 0)
            season_id(i).comp_id(j).cost = Val(frmAddContractCost1.txtItem(1).Text)
            season_id(i).comp_id(j).tax = Val(frmAddContractCost1.txtItem(2).Text)
            season_id(i).comp_id(j).GST_net = Val(frmAddContractCost1.txtItem(3).Text)
            
            season_id(i).comp_id(j).wkend_cost = Val(frmAddContractCost1.txtItem(4).Text)
            season_id(i).comp_id(j).wkend_tax = Val(frmAddContractCost1.txtItem(5).Text)
            season_id(i).comp_id(j).wkend_GST = Val(frmAddContractCost1.txtItem(6).Text)
            
            Unload frmAddContractCost1
            Set frmAddContractCost1 = Nothing
            Call lstSeason_Click
            
            flemnu(0).enabled = True
            btnSel(0).enabled = True
        End If
        
    Case 1:     'Delete Component
        If lstSeason.ListIndex < 0 Then Exit Sub
        
        grdCost.col = 1
        grdCost.row = grdCost.rowsel
        If Len(grdCost.Text) < 1 Or grdCost.row = 0 Then Exit Sub
        
        If MsgBox("Are you sure you want to Delete this Price Component", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If
        i = lstSeason.ListIndex + 1
        season_id(i).comp_id(grdCost.RowData(grdCost.row)).counter = 0
        
        Call lstSeason_Click
        
        flemnu(0).enabled = True
        btnSel(0).enabled = True
        
    Case 2:     'Modify Component
        If lstSeason.ListIndex < 0 Then Exit Sub
        
        gCHANGEITEM = False
        gDETAILMOD = True
        i = lstSeason.ListIndex + 1
        If grdCost.row > UBound(season_id(i).comp_id) Then Exit Sub
        
        j = season_id(i).comp_id(grdCost.RowData(grdCost.row)).counter
        LoadVBForm frmAddContractCost1
        frmAddContractCost1.Caption = "Modify " & frmAddContractCost1.Caption & " [" & cmbGuest.Text & "]"
        frmAddContractCost1.Tag = suptype
        If Len(Trim$(season_id(i).comp_id(j).Duration)) > 0 Then
            frmAddContractCost1.txtItem(11).Text = season_id(i).comp_id(j).Duration
        Else
            frmAddContractCost1.txtItem(11).Text = ""
        End If
        
        frmAddContractCost1.cmbDesc.Tag = season_id(i).comp_id(j).price_desc
        frmAddContractCost1.cmbRate.Tag = season_id(i).comp_id(j).rate_type - 1
        frmAddContractCost1.txtItem(0).Text = Val(season_id(i).comp_id(j).quantity)
        
        frmAddContractCost1.chkActual.Value = IIf(season_id(i).comp_id(j).actual_flag = 1, vbChecked, vbUnchecked)
        
        frmAddContractCost1.txtItem(1).Text = Format(season_id(i).comp_id(j).cost, "###0.00;-###0.00")
        frmAddContractCost1.txtItem(2).Text = Format(season_id(i).comp_id(j).tax, "###0.00;-###0.00")
        frmAddContractCost1.txtItem(3).Text = Format(season_id(i).comp_id(j).GST_net, "###0.00;-###0.00")
        
        frmAddContractCost1.txtItem(4).Text = Format(season_id(i).comp_id(j).wkend_cost, "###0.00;-###0.00")
        frmAddContractCost1.txtItem(5).Text = Format(season_id(i).comp_id(j).wkend_tax, "###0.00;-###0.00")
        frmAddContractCost1.txtItem(6).Text = Format(season_id(i).comp_id(j).wkend_GST, "###0.00;-###0.00")
        
        frmAddContractCost1.Show vbModal
        
        If gCHANGEITEM Then
            season_id(i).comp_id(j).price_desc = frmAddContractCost1.cmbDesc.ItemData(frmAddContractCost1.cmbDesc.ListIndex)
            season_id(i).comp_id(j).cost_str = Trim$(frmAddContractCost1.cmbDesc.List(frmAddContractCost1.cmbDesc.ListIndex))
            season_id(i).comp_id(j).quantity = Val(frmAddContractCost1.txtItem(0).Text)
            season_id(i).comp_id(j).rate_type = frmAddContractCost1.cmbRate.ListIndex + 1
            If suptype = 5 And frmAddContractCost1.cmbRate.ListIndex = 1 Then
                season_id(i).comp_id(j).Duration = Val(frmAddContractCost1.txtItem(11).Text)
            Else
                season_id(i).comp_id(j).Duration = ""
            End If
            
            season_id(i).comp_id(j).actual_flag = IIf(frmAddContractCost1.chkActual.Value = vbChecked, 1, 0)
            
            season_id(i).comp_id(j).cost = Val(frmAddContractCost1.txtItem(1).Text)
            season_id(i).comp_id(j).tax = Val(frmAddContractCost1.txtItem(2).Text)
            season_id(i).comp_id(j).GST_net = Val(frmAddContractCost1.txtItem(3).Text)
            
            season_id(i).comp_id(j).wkend_cost = Val(frmAddContractCost1.txtItem(4).Text)
            season_id(i).comp_id(j).wkend_tax = Val(frmAddContractCost1.txtItem(5).Text)
            season_id(i).comp_id(j).wkend_GST = Val(frmAddContractCost1.txtItem(6).Text)
            
            Unload frmAddContractCost1
            Set frmAddContractCost1 = Nothing
            
            Call lstSeason_Click
            flemnu(0).enabled = True
            btnSel(0).enabled = True
        End If
        
    End Select
    
End Sub

Private Sub datmnu_Click(Index As Integer)
Dim i           As Integer
Dim l           As Integer
Dim j           As Integer
Dim k           As Integer
Dim daystr      As String
Dim wkend       As String
Dim txtSQL$
    
    Select Case Index
    Case 0:     'Add Date Range
        gCHANGEITEM = False
        If lstSeason.ListIndex < 0 Then Exit Sub
        
        i = lstSeason.ListIndex + 1
        LoadVBForm frmAddContractCost2
        frmAddContractCost2.Caption = "Add " & frmAddContractCost2.Caption
        If suptype <> 1 Then
            frmAddContractCost2.Frame2.enabled = False
        End If
        frmAddContractCost2.Tag = Me.Tag
        If UBound(season_id(i).date_id) > 0 Then
            frmAddContractCost2.dtItem(0).Value = DateAdd("d", 1, season_id(i).date_id(UBound(season_id(i).date_id)).endDate)
            frmAddContractCost2.dtItem(1).Value = DateAdd("d", 1, season_id(i).date_id(UBound(season_id(i).date_id)).endDate)
            frmAddContractCost2.fraSell.Tag = season_id(i).date_id(UBound(season_id(i).date_id)).days_def
            If Trim$(season_id(i).date_id(UBound(season_id(i).date_id)).pool) = "FREESALE" Then
                frmAddContractCost2.optAllot(0).Value = True
            ElseIf Trim$(season_id(i).date_id(UBound(season_id(i).date_id)).pool) = "ONREQUEST" Then
                frmAddContractCost2.optAllot(1).Value = True
            Else
                frmAddContractCost2.optAllot(2).Value = True
            End If
            frmAddContractCost2.txtItem(5).Text = season_id(i).date_id(UBound(season_id(i).date_id)).pool
            frmAddContractCost2.txtItem(6).Text = season_id(i).date_id(UBound(season_id(i).date_id)).comments2
            frmAddContractCost2.txtItem(7).Text = season_id(i).date_id(UBound(season_id(i).date_id)).comments
            If suptype = 1 Then
                frmAddContractCost2.Frame2.enabled = True
            Else
                frmAddContractCost2.Frame2.enabled = False
            End If
            If Len(Trim$(season_id(i).date_id(UBound(season_id(i).date_id)).free)) > 0 Then
                If InStr(season_id(i).date_id(UBound(season_id(i).date_id)).free, "P") <= 0 Then
                    frmAddContractCost2.optFree(1).Value = True
                    frmAddContractCost2.txtItem(3).Text = Val(mId(Trim$(season_id(i).date_id(UBound(season_id(i).date_id)).free), 5, 2))
                    frmAddContractCost2.txtItem(4).Text = Val(mId(Trim$(season_id(i).date_id(UBound(season_id(i).date_id)).free), 3, 2))
                Else
                    frmAddContractCost2.optFree(2).Value = True
                    frmAddContractCost2.txtItem(0).Text = Val(mId(Trim$(season_id(i).date_id(UBound(season_id(i).date_id)).free), 4, 2))
                    frmAddContractCost2.txtItem(1).Text = Val(mId(Trim$(season_id(i).date_id(UBound(season_id(i).date_id)).free), 6, 2))
                    frmAddContractCost2.txtItem(2).Text = Val(mId(Trim$(season_id(i).date_id(UBound(season_id(i).date_id)).free), 8, 2))
                End If
            End If
            frmAddContractCost2.chkVouch.Value = season_id(i).date_id(UBound(season_id(i).date_id)).voucher
        End If
        txtSQL$ = "SELECT start_date, end_date FROM contract WHERE contract_id = " & Val(Me.Tag)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            If UBound(season_id(i).date_id) <= 0 Then
                frmAddContractCost2.dtItem(0).Value = Format(RECSET(0)("start_date"), gDateFmt)
                frmAddContractCost2.dtItem(1).Value = Format(RECSET(0)("end_Date"), gDateFmt)
            End If
        End If
        frmAddContractCost2.Show vbModal
        
        If gCHANGEITEM Then
            k = UBound(season_id(i).date_id) + 1
            ReDim Preserve season_id(i).date_id(k)
            season_id(i).date_id(k).counter = k
            season_id(i).date_id(k).begDate = frmAddContractCost2.dtItem(0).Value
            season_id(i).date_id(k).endDate = frmAddContractCost2.dtItem(1).Value
            season_id(i).date_id(k).consecutive = frmAddContractCost2.chkCon.Value
            season_id(i).date_id(k).share_type = frmAddContractCost2.chkShare.Value
            daystr = ""
            For l = 0 To 6
                If frmAddContractCost2.chkselldate(l).Value = 1 Then
                    daystr = daystr & frmAddContractCost2.chkselldate(l).Tag
                Else
                    daystr = daystr & "-"
                End If
            Next l
            season_id(i).date_id(k).days_def = daystr
            daystr = ""
            For l = 0 To 6
                If frmAddContractCost2.chkWkend(l).Value = 1 Then
                    daystr = daystr & frmAddContractCost2.chkWkend(l).Tag
                Else
                    daystr = daystr & "-"
                End If
            Next l
            season_id(i).date_id(k).wkend_def = daystr
            season_id(i).date_id(k).voucher = frmAddContractCost2.chkVouch.Value
            season_id(i).date_id(k).pool = frmAddContractCost2.txtItem(5).Text
            season_id(i).date_id(k).comments = frmAddContractCost2.txtItem(7).Text
            season_id(i).date_id(k).comments2 = frmAddContractCost2.txtItem(6).Text
            
            If frmAddContractCost2.optFree(1).Value = True Then
                season_id(i).date_id(k).free = "FR" & Format(frmAddContractCost2.txtItem(4).Text, "00") & Format(frmAddContractCost2.txtItem(3).Text, "00")
            ElseIf frmAddContractCost2.optFree(2).Value = True Then
                season_id(i).date_id(k).free = "FRP" & Format(frmAddContractCost2.txtItem(0).Text, "00") & Format(frmAddContractCost2.txtItem(1).Text, "00") & Format(frmAddContractCost2.txtItem(2).Text, "00")
            Else
                season_id(i).date_id(k).free = ""
            End If
            
            lstSeason.ListIndex = i - 1
            lstSeason_Click
            Unload frmAddContractCost2
            Set frmAddContractCost2 = Nothing
    
            flemnu(0).enabled = True
            btnSel(0).enabled = True
        End If
        
    Case 1:     'Delete Date Range
        If lstSeason.ListIndex < 0 Then Exit Sub
        
        If grdDate.row < grdDate.FixedRows + grdDate.row Then
            If MsgBox("Are you sure you want to Delete this Date Range", vbYesNo, GetAppTitle) = vbNo Then
                Exit Sub
            End If
            season_id(lstSeason.ListIndex + 1).date_id(grdDate.RowData(grdDate.row)).counter = 0
            lstSeason_Click
            
            flemnu(0).enabled = True
            btnSel(0).enabled = True
        End If
        
    Case 2:     'Modify Date Range
        If lstSeason.ListIndex < 0 Then Exit Sub

        gCHANGEITEM = False
        gDETAILMOD = True

        LoadVBForm frmAddContractCost2
        frmAddContractCost2.Caption = "Modify " & frmAddContractCost2.Caption
        If suptype <> 1 Then
            frmAddContractCost2.Frame2.enabled = False
        End If
        frmAddContractCost2.Tag = Me.Tag
        i = lstSeason.ListIndex + 1
        j = season_id(i).date_id(grdDate.RowData(grdDate.row)).counter
        frmAddContractCost2.dtItem(0).Value = Format(season_id(i).date_id(j).begDate, gDateFmt)
        frmAddContractCost2.dtItem(1).Value = Format(season_id(i).date_id(j).endDate, gDateFmt)
        If Trim$(season_id(i).date_id(grdDate.RowData(grdDate.row)).pool) = "FREESALE" Then
            frmAddContractCost2.optAllot(0).Value = True
        ElseIf Trim$(season_id(i).date_id(grdDate.RowData(grdDate.row)).pool) = "ONREQUEST" Then
            frmAddContractCost2.optAllot(1).Value = True
        Else
            frmAddContractCost2.optAllot(2).Value = True
        End If
        frmAddContractCost2.txtItem(5).Text = season_id(i).date_id(j).pool
        frmAddContractCost2.txtItem(6).Text = season_id(i).date_id(j).comments2
        frmAddContractCost2.txtItem(7).Text = season_id(i).date_id(j).comments
        frmAddContractCost2.chkCon.Value = season_id(i).date_id(j).consecutive
        frmAddContractCost2.chkShare.Value = season_id(i).date_id(j).share_type
        frmAddContractCost2.chkVouch.Value = season_id(i).date_id(j).voucher
        frmAddContractCost2.fraSell.Tag = season_id(i).date_id(j).days_def
        frmAddContractCost2.fraWknd.Tag = season_id(i).date_id(j).wkend_def
        
        If suptype = 1 Then
            frmAddContractCost2.Frame2.enabled = True
        Else
            frmAddContractCost2.Frame2.enabled = False
        End If
        
        If Len(Trim$(season_id(i).date_id(grdDate.RowData(grdDate.row)).free)) > 0 Then
            If Left$(season_id(i).date_id(grdDate.RowData(grdDate.row)).free, 2) = "FR" Then
                If InStr(season_id(i).date_id(grdDate.RowData(grdDate.row)).free, "P") <= 0 Then
                    frmAddContractCost2.optFree(1).Value = True
                    frmAddContractCost2.txtItem(3).Text = Val(mId(Trim$(season_id(i).date_id(grdDate.RowData(grdDate.row)).free), 5, 2))
                    frmAddContractCost2.txtItem(4).Text = Val(mId(Trim$(season_id(i).date_id(grdDate.RowData(grdDate.row)).free), 3, 2))
                Else
                    frmAddContractCost2.optFree(2).Value = True
                    frmAddContractCost2.txtItem(0).Text = Val(mId(Trim$(season_id(i).date_id(grdDate.RowData(grdDate.row)).free), 4, 2))
                    frmAddContractCost2.txtItem(1).Text = Val(mId(Trim$(season_id(i).date_id(grdDate.RowData(grdDate.row)).free), 6, 2))
                    frmAddContractCost2.txtItem(2).Text = Val(mId(Trim$(season_id(i).date_id(grdDate.RowData(grdDate.row)).free), 8, 2))
                End If
            End If
        End If
                
        frmAddContractCost2.Show vbModal

        If gCHANGEITEM Then
            season_id(i).date_id(j).begDate = frmAddContractCost2.dtItem(0).Value
            season_id(i).date_id(j).endDate = frmAddContractCost2.dtItem(1).Value
            season_id(i).date_id(j).pool = frmAddContractCost2.txtItem(5).Text
            season_id(i).date_id(j).comments2 = frmAddContractCost2.txtItem(6).Text
            season_id(i).date_id(j).comments = frmAddContractCost2.txtItem(7).Text
            season_id(i).date_id(j).consecutive = frmAddContractCost2.chkCon.Value
            season_id(i).date_id(j).share_type = frmAddContractCost2.chkShare.Value
            season_id(i).date_id(j).voucher = frmAddContractCost2.chkVouch.Value
            For l = 0 To 6
                If frmAddContractCost2.chkselldate(l).Value = 1 Then
                    daystr = daystr & frmAddContractCost2.chkselldate(l).Tag
                Else
                    daystr = daystr & "-"
                End If
            Next l
            season_id(i).date_id(j).days_def = daystr
            daystr = ""
            For l = 0 To 6
                If frmAddContractCost2.chkWkend(l).Value = 1 Then
                    daystr = daystr & frmAddContractCost2.chkWkend(l).Tag
                Else
                    daystr = daystr & "-"
                End If
            Next l
            season_id(i).date_id(j).wkend_def = daystr
            
            If frmAddContractCost2.optFree(1).Value = True Then
                season_id(i).date_id(j).free = "FR" & Format(frmAddContractCost2.txtItem(4).Text, "00") & Format(frmAddContractCost2.txtItem(3).Text, "00")
            ElseIf frmAddContractCost2.optFree(2).Value = True Then
                season_id(i).date_id(j).free = "FRP" & Format(frmAddContractCost2.txtItem(0).Text, "00") & Format(frmAddContractCost2.txtItem(1).Text, "00") & Format(frmAddContractCost2.txtItem(2).Text, "00")
            Else
                season_id(i).date_id(j).free = ""
            End If
            
            lstSeason.ListIndex = i - 1
            lstSeason_Click

            Unload frmAddContractCost2
            Set frmAddContractCost2 = Nothing

            flemnu(0).enabled = True
            btnSel(0).enabled = True
        End If
    End Select
    
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$
Dim i           As Integer
Dim j           As Integer
Dim k           As Integer
Dim l           As Integer
Dim txtSupp     As String
Dim inSeason    As Integer
Dim rcds&
Dim update_last_modify_date As Boolean

    Select Case Index
    Case 0:     'Save
        If lstSeason.ListCount <= 0 Then
            Call MsgBox("No Seasons have been Entered for this Guest Configuration.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        If lstSup.ListCount <= 0 Then
            Call MsgBox("You must select a Supplier before saving.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        If Not IsNumeric(txtItem(0).Text) Then
            Call MsgBox("The Min Amount must be filled out with a number.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        If Not IsNumeric(txtItem(1).Text) Then
            Call MsgBox("The Max Amount must be filled out with a number.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        If Val(txtItem(0).Text) > Val(txtItem(1).Text) Then
            Call MsgBox("The Min cannot exceed the Max.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        For i = 0 To lstSeason.ListCount - 1
            If UBound(season_id(i + 1).date_id) <= 0 Then
                Call MsgBox("No Date Ranges have been Entered for this Season " & i + 1 & ".", vbExclamation, GetAppTitle)
                lstSeason.ListIndex = i
                Exit Sub
            End If
            If UBound(season_id(i + 1).comp_id) <= 0 Then
                Call MsgBox("No Costing Components have been Entered for this Season " & i + 1 & ".", vbExclamation, GetAppTitle)
                lstSeason.ListIndex = i
                Exit Sub
            End If
        Next i

        For i = 1 To lstSeason.ListCount
            For j = 1 To UBound(season_id(i).date_id)
                If season_id(i).date_id(j).counter > 0 Then
                    For k = i To lstSeason.ListCount
                        If i = k Then
                            For l = (j + 1) To UBound(season_id(k).date_id)
                                If season_id(k).date_id(l).counter > 0 Then
                                    If (season_id(i).date_id(j).begDate >= season_id(k).date_id(l).begDate And season_id(i).date_id(j).begDate <= season_id(k).date_id(l).endDate) Or (season_id(i).date_id(j).endDate >= season_id(k).date_id(l).begDate And season_id(i).date_id(j).endDate <= season_id(k).date_id(l).endDate) Then
                                        Call MsgBox("Date Range " & Format(season_id(i).date_id(j).begDate, gDateFmt) & " - " & Format(season_id(i).date_id(j).endDate, gDateFmt) & " in " & lstSeason.List(i) & vbCrLf & " Conflicts with the date range " & Format(season_id(k).date_id(l).begDate, gDateFmt) & " - " & Format(season_id(k).date_id(l).endDate, gDateFmt) & " in " & lstSeason.List(k - 1) & vbCrLf & "Please adjust one of the Date Ranges.", vbExclamation, GetAppTitle)
                                        Exit Sub
                                    End If
                                End If
                            Next l
                        Else
                            For l = 1 To UBound(season_id(k).date_id)
                                If season_id(k).date_id(l).counter > 0 Then
                                    If (season_id(i).date_id(j).begDate >= season_id(k).date_id(l).begDate And season_id(i).date_id(j).begDate <= season_id(k).date_id(l).endDate) Or (season_id(i).date_id(j).endDate >= season_id(k).date_id(l).begDate And season_id(i).date_id(j).endDate <= season_id(k).date_id(l).endDate) Then
                                        Call MsgBox("Date Range " & Format(season_id(i).date_id(j).begDate, gDateFmt) & " - " & Format(season_id(i).date_id(j).endDate, gDateFmt) & " in " & lstSeason.List(i - 1) & vbCrLf & " Conflicts with the date range " & Format(season_id(k).date_id(l).begDate, gDateFmt) & " - " & Format(season_id(k).date_id(l).endDate, gDateFmt) & " in " & lstSeason.List(k - 1) & vbCrLf & "Please adjust one of the Date Ranges.", vbExclamation, GetAppTitle)
                                        Exit Sub
                                    End If
                                End If
                            Next l
                        End If
                    Next k
                End If
            Next j
        Next i

        gDB.BeginTrans
        If gMODIFY Then
            For i = 0 To lstSup.ListCount - 1
                If i = 0 Then
                    txtSupp = lstSup.ItemData(i)
                Else
                    txtSupp = txtSupp & ", " & lstSup.ItemData(i)
                End If
            Next i
            txtSQL$ = "DELETE FROM contract_detail WHERE contract_id = " & Me.Tag & " AND supplier_id in (" & txtSupp & ") AND guest_config_id = " & cmbGuest.Tag & " AND room_type_id = " & cmbRoom.Tag & " AND code1 = " & cmbBoard.Tag & " AND min_config = " & txtItem(0).Tag & " AND max_config = " & txtItem(1).Tag
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
        End If
        For i = 0 To lstSeason.ListCount - 1
            For j = 1 To UBound(season_id(i + 1).date_id)
                If season_id(i + 1).date_id(j).counter > 0 Then
                    For k = 1 To UBound(season_id(i + 1).comp_id)
                        If season_id(i + 1).comp_id(k).counter > 0 Then
                            For l = 0 To lstSup.ListCount - 1
                                txtSQL$ = "INSERT INTO contract_detail (contract_id, supplier_id, guest_config_id, room_type_id, code1, max_child_age, start_date, end_date, price_desc, price_quantity, wkend_def, actual_flag, cost, tax, GST_net, wkend_cost, wkend_tax, wkend_GST, min_config, max_config, share_type, consecutive, free_code, pool_code, comments, comments2, season_no, voucher, days_of_week, rate_type, required) VALUES "
                                txtSQL$ = txtSQL$ & "(" & Me.Tag & ", " & lstSup.ItemData(l) & ", " & cmbGuest.ItemData(cmbGuest.ListIndex) & ", " & cmbRoom.ItemData(cmbRoom.ListIndex) & ", " & cmbBoard.ItemData(cmbBoard.ListIndex) & ", " & txtItem(3).Text & ", '" & Format(season_id(i + 1).date_id(j).begDate, "dd mmm yyyy") & "', '" & Format(season_id(i + 1).date_id(j).endDate, "dd mmm yyyy") & "', "
                                txtSQL$ = txtSQL$ & season_id(i + 1).comp_id(k).price_desc & ", " & season_id(i + 1).comp_id(k).quantity & ", '" & season_id(i + 1).date_id(j).wkend_def & "', " & season_id(i + 1).comp_id(k).actual_flag & ", " & season_id(i + 1).comp_id(k).cost & ", " & season_id(i + 1).comp_id(k).tax & ", " & season_id(i + 1).comp_id(k).GST_net & ", " & season_id(i + 1).comp_id(k).wkend_cost & ", " & season_id(i + 1).comp_id(k).wkend_tax & ", " & season_id(i + 1).comp_id(k).wkend_GST
                                txtSQL$ = txtSQL$ & ", " & txtItem(0).Text & ", " & txtItem(1).Text & ", " & season_id(i + 1).date_id(j).share_type & ", "
                                If suptype = 1 Then
                                    txtSQL$ = txtSQL$ & season_id(i + 1).date_id(j).consecutive & ", '" & season_id(i + 1).date_id(j).free & "', '" & season_id(i + 1).date_id(j).pool & "', '" & FixQuote(season_id(i + 1).date_id(j).comments) & "', '" & FixQuote(season_id(i + 1).date_id(j).comments2) & "', " & i + 1 & ", " & season_id(i + 1).date_id(j).voucher & ", '" & season_id(i + 1).date_id(j).days_def & "', " & season_id(i + 1).comp_id(k).rate_type & ""
                                Else
                                    txtSQL$ = txtSQL$ & season_id(i + 1).date_id(j).consecutive & ", '" & season_id(i + 1).comp_id(k).Duration & "', '" & season_id(i + 1).date_id(j).pool & "', '" & FixQuote(season_id(i + 1).date_id(j).comments) & "', '" & FixQuote(season_id(i + 1).date_id(j).comments2) & "', " & i + 1 & ", " & season_id(i + 1).date_id(j).voucher & ", '" & season_id(i + 1).date_id(j).days_def & "', " & season_id(i + 1).comp_id(k).rate_type & ""
                                End If
                                If Right$(lstSup.List(i), 5) = "(Req)" Then
                                    txtSQL$ = txtSQL$ & ", 0)"
                                Else
                                    txtSQL$ = txtSQL$ & ", 1)"
                                End If
                                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                                    gDB.RollbackTrans
                                    Exit Sub
                                End If
                            Next l
                        End If
                    Next k
                End If
            Next j
        Next i
        txtSQL$ = "UPDATE contract SET last_modify_date = '" & Format(Now, gDateFmt) & "' WHERE contract_id = " & Val(Me.Tag)
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            gDB.RollbackTrans
            Exit Sub
        End If
        gDB.CommitTrans
        gCHANGE = True
        If gMODIFY Then
            Call PriceAudit
        End If
        Call MsgBox("Your Data has been Successfully Saved.", vbExclamation, GetAppTitle)
        Unload Me
        
    Case 2:     'Close
        Unload Me
    End Select
    
End Sub

Private Sub Form_Activate()

Dim txtSQL$
Dim i           As Integer
Dim j           As Integer
Dim k           As Integer
Dim x           As Integer
Dim lastSeason  As Integer
Dim lastPrice   As Integer
Dim newComp     As Integer
Dim rcds&
Dim lastBDate   As Date
Dim lastEDate   As Date

    If Loading Then
          suptype = Callfrm.grdCnt.TextMatrix(Callfrm.grdCnt.row, 8)
        
        Nseason = 0
        Select Case suptype
        Case 1:     'Hotel
            txtSQL$ = "SELECT guest_config_id, description FROM supplier_guest_config_view ORDER BY guest_config_id"
            Call LoadBox(cmbGuest, txtSQL$, 0)
            txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'HOTEL CATEGORY' AND id > 0 ORDER BY description"
            Call LoadBox(cmbRoom, txtSQL$, 0)
            txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'BOARD ARRANGEMENT ' AND id > 0 ORDER BY description"
            Call LoadBox(cmbBoard, txtSQL$, 0)
            lbl(4).Caption = "&Min/Max Nights:"
            
        Case 2:     'Transfer
            cmbGuest.AddItem "Per Item"
            cmbGuest.ItemData(cmbGuest.NewIndex) = 1
            cmbGuest.AddItem "Per Person", 1
            cmbGuest.ItemData(cmbGuest.NewIndex) = 2
            cmbGuest.ListIndex = 0
            
            txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'TRANSFER CATEGORY' AND id > 0 ORDER BY description"
            Call LoadBox(cmbRoom, txtSQL$, 0)
            txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'FIT PRICE CATEGORY' AND id > 0 ORDER BY description"
            Call LoadBox(cmbBoard, txtSQL$, 0)
            
            lbl(4).Caption = "&Min/Max Pax:"
            
        Case 3:     'Guide
            cmbGuest.AddItem "Per Item"
            cmbGuest.ItemData(cmbGuest.NewIndex) = 1
            cmbGuest.AddItem "Per Person", 1
            cmbGuest.ItemData(cmbGuest.NewIndex) = 2
            cmbGuest.ListIndex = 0
            
            txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'GUIDE CATEGORY' AND id > 0 ORDER BY description"
            Call LoadBox(cmbRoom, txtSQL$, 0)
            
            txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'FIT PRICE CATEGORY' AND id > 0 ORDER BY description"
            Call LoadBox(cmbBoard, txtSQL$, 0)
            
            lbl(4).Caption = "&Min/Max Pax:"
            
        Case 4:     'Bus
            cmbGuest.AddItem "Per Item"
            cmbGuest.ItemData(cmbGuest.NewIndex) = 1
            cmbGuest.AddItem "Per Person", 1
            cmbGuest.ItemData(cmbGuest.NewIndex) = 2
            cmbGuest.ListIndex = 0
            
            txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'BUS CATEGORY' AND id > 0 ORDER BY description"
            Call LoadBox(cmbRoom, txtSQL$, 0)
            
            txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'FIT PRICE CATEGORY' AND id > 0 ORDER BY description"
            Call LoadBox(cmbBoard, txtSQL$, 0)
           
            lbl(4).Caption = "&Min/Max Pax:"
            
        Case 5:     'Misc
            cmbGuest.AddItem "Per Item"
            cmbGuest.ItemData(cmbGuest.NewIndex) = 1
            cmbGuest.AddItem "Per Person", 1
            cmbGuest.ItemData(cmbGuest.NewIndex) = 2
            cmbGuest.ListIndex = 0
            
            txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'MISC CATEGORY' AND id > 0 ORDER BY description"
            Call LoadBox(cmbRoom, txtSQL$, 0)
            txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'FIT PRICE CATEGORY' AND id > 0 ORDER BY description"
            Call LoadBox(cmbBoard, txtSQL$, 0)
                     
            lbl(4).Caption = "&Min/Max Pax:"
            
        Case 6:     'Rail
            cmbGuest.AddItem "Per Item"
            cmbGuest.ItemData(cmbGuest.NewIndex) = 1
            cmbGuest.AddItem "Per Person", 1
            cmbGuest.ItemData(cmbGuest.NewIndex) = 2
            cmbGuest.ListIndex = 0
            
            txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'RAIL CATEGORY' AND id > 0 ORDER BY description"
            Call LoadBox(cmbRoom, txtSQL$, 0)
            txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'FIT PRICE CATEGORY' AND id > 0 ORDER BY description"
            Call LoadBox(cmbBoard, txtSQL$, 0)
                     
            lbl(4).Caption = "&Min/Max Pax:"
            
        Case 8:     'FO / Land
            txtSQL$ = "SELECT guest_config_id, guest_desc FROM supplier_guest_config ORDER BY guest_config_id"
            Call LoadBox(cmbGuest, txtSQL$, 0)
            
            cmbRoom.AddItem ""
            cmbRoom.ItemData(cmbRoom.NewIndex) = 0
            cmbRoom.ListIndex = 0
            
            txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'FIT PRICE CATEGORY' AND id > 0 ORDER BY description"
            Call LoadBox(cmbBoard, txtSQL$, 0)
            lbl(4).Caption = "&Min/Max Pax:"
        
        Case 10:     'Cruise
            txtSQL$ = "SELECT guest_config_id, description FROM supplier_guest_config_view ORDER BY guest_config_id"
            Call LoadBox(cmbGuest, txtSQL$, 0)
            txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'CRUISE CATEGORY' AND id > 0 ORDER BY description"
            Call LoadBox_wText(cmbRoom, txtSQL$, 0, "[None]")
            txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'BOARD ARRANGEMENT ' AND id > 0 ORDER BY description"
            Call LoadBox(cmbBoard, txtSQL$, 0)
            lbl(4).Caption = "&Min/Max Days:"
            
        Case 11:    'Car Rental
            cmbGuest.AddItem "Per Item"
            cmbGuest.ItemData(cmbGuest.NewIndex) = 1
            cmbGuest.AddItem "Per Person", 1
            cmbGuest.ItemData(cmbGuest.NewIndex) = 2
            cmbGuest.ListIndex = 0
            
            txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'CAR CATEGORY' AND id > 0 ORDER BY description"
            Call LoadBox(cmbRoom, txtSQL$, 0)
            cmbRoom.ListIndex = 0
            
            cmbBoard.AddItem ""
            cmbBoard.ItemData(cmbBoard.NewIndex) = 0
            cmbBoard.ListIndex = 0
            
            lbl(4).Caption = "&Min/Max Days:"
        
        Case 12:     'Rail
            txtSQL$ = "SELECT guest_config_id, description FROM supplier_guest_config_view ORDER BY guest_config_id"
            Call LoadBox(cmbGuest, txtSQL$, 0)
            txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'RAIL CATEGORY' AND id > 0 ORDER BY lookup.description"
            Call LoadBox_wText(cmbRoom, txtSQL$, 0, "[None]")
            txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'MEAL ARRANGEMENT ' AND id > 0 ORDER BY lookup.description"
            Call LoadBox(cmbBoard, txtSQL$, 0)
            lbl(4).Caption = "&Min/Max Days:"
        End Select
        
        Call ChooseItem(cmbGuest, Val(cmbGuest.Tag))
        Call ChooseItem(cmbRoom, Val(cmbRoom.Tag))
        Call ChooseItem(cmbBoard, Val(cmbBoard.Tag))
        If Len(txtItem(0).Tag) > 0 Or Len(txtItem(0).Tag) > 0 Then
            txtItem(0).Text = Val(txtItem(0).Tag)
            txtItem(1).Text = Val(txtItem(1).Tag)
        End If
        
        ReDim season_id(0)
        If gMODIFY Then
            If lbl(0).Tag = "S" Or lbl(0).Tag = "I" Then
                For i = 1 To 4
                    mnu(i).enabled = False
                Next i
                For i = 0 To 2
                    datmnu(i).enabled = False
                    commnu(i).enabled = False
                Next i
                For i = 0 To 4
                    If i <> 2 Then
                        If i = 4 Then
                            supmnu(i).enabled = False
                        Else
                            supmnu(i).enabled = False
                            seamnu(i).enabled = False
                        End If
                    End If
                Next
                cmbGuest.enabled = False
                cmbRoom.enabled = False
                cmbBoard.enabled = False
                txtItem(0).enabled = False
                txtItem(1).enabled = False
                txtItem(3).enabled = False
            Else
                For i = 1 To 4
                    mnu(i).enabled = True
                Next i
                For i = 0 To 2
                    datmnu(i).enabled = True
                    commnu(i).enabled = True
                Next i
                For i = 0 To 4
                    If i <> 2 Then
                        If i = 4 Then
                            supmnu(i).enabled = True
                        Else
                            supmnu(i).enabled = True
                            seamnu(i).enabled = True
                        End If
                    End If
                Next
                cmbGuest.enabled = True
                cmbRoom.enabled = True
                cmbBoard.enabled = True
                txtItem(0).enabled = True
                txtItem(1).enabled = True
                txtItem(3).enabled = True
            End If
            
            Select Case suptype
            Case 1, 8, 10, 12:
                txtSQL$ = "SELECT contract_detail.*, lookup.description AS cost_str FROM contract_detail, lookup WHERE contract_id = " & Me.Tag & " AND supplier_id = " & lstSup.ItemData(0) & " AND guest_config_id = " & cmbGuest.Tag & " AND code1 = " & cmbBoard.Tag & " AND room_type_id = " & cmbRoom.Tag & " AND min_config = " & txtItem(0).Text & " AND max_config = " & txtItem(1).Text & " AND contract_detail.price_desc = lookup.id AND lookup.type = 'FIT PRICE CATEGORY' ORDER BY season_no, start_date"
            Case Else
                If cmbGuest.ItemData(cmbGuest.ListIndex) = 1 Then
                    txtSQL$ = "SELECT contract_detail.*, 'Per Item' AS cost_str FROM contract_detail WHERE contract_id = " & Me.Tag & " AND supplier_id = " & lstSup.ItemData(0) & " AND guest_config_id = " & cmbGuest.Tag & " AND code1 = " & cmbBoard.Tag & " AND room_type_id = " & cmbRoom.Tag & " AND min_config = " & txtItem(0).Text & " AND max_config = " & txtItem(1).Text & " ORDER BY season_no, start_date"
                Else
                    txtSQL$ = "SELECT contract_detail.*, 'Per Person' AS cost_str FROM contract_detail WHERE contract_id = " & Me.Tag & " AND supplier_id = " & lstSup.ItemData(0) & " AND guest_config_id = " & cmbGuest.Tag & " AND code1 = " & cmbBoard.Tag & " AND room_type_id = " & cmbRoom.Tag & " AND min_config = " & txtItem(0).Text & " AND max_config = " & txtItem(1).Text & " ORDER BY season_no, start_date"
                End If
            End Select
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                txtItem(3).Text = RECSET(0)("max_child_age")
                i = 0
                lastSeason = 0
                lastPrice = 0
                lastBDate = "1/1/1900"
                lastEDate = "1/1/1900"
                Do Until RECSET(0).EOF
                    If lastSeason <> RECSET(0)("season_no") Then
                        lstSeason.AddItem "Season " & RECSET(0)("season_no")
                        x = UBound(season_id) + 1
                        ReDim Preserve season_id(x)
                        ReDim season_id(x).comp_id(0)
                        ReDim season_id(x).date_id(0)
                        season_id(x).new_season = 0
                        lastPrice = 0

                        i = UBound(season_id(x).date_id) + 1
                        ReDim Preserve season_id(x).date_id(i)
                        season_id(x).date_id(i).counter = i
                        season_id(x).date_id(i).begDate = Format(RECSET(0)("start_date"), gDateFmt)
                        season_id(x).date_id(i).endDate = Format(RECSET(0)("end_date"), gDateFmt)
                        season_id(x).date_id(i).consecutive = RECSET(0)("consecutive")
                        season_id(x).date_id(i).share_type = RECSET(0)("share_type")
                        season_id(x).date_id(i).voucher = RECSET(0)("voucher")
                        season_id(x).date_id(i).days_def = RECSET(0)("days_of_week")
                        season_id(x).date_id(i).wkend_def = RECSET(0)("wkend_def")
                        season_id(x).date_id(i).pool = RECSET(0)("pool_code")
                        season_id(x).date_id(i).comments = Trim$(RECSET(0)("comments"))
                        season_id(x).date_id(i).comments2 = Trim$(RECSET(0)("comments2"))
                        season_id(x).date_id(i).free = RECSET(0)("free_code")
                        newComp = 1

                    ElseIf Format(lastBDate, gDateFmt) <> Format(RECSET(0)("start_date"), gDateFmt) Or Format(lastEDate, gDateFmt) <> Format(RECSET(0)("end_date"), gDateFmt) Then
                        i = UBound(season_id(x).date_id) + 1
                        ReDim Preserve season_id(x).date_id(i)
                        season_id(x).date_id(i).counter = i
                        season_id(x).date_id(i).begDate = Format(RECSET(0)("start_date"), gDateFmt)
                        season_id(x).date_id(i).endDate = Format(RECSET(0)("end_date"), gDateFmt)
                        season_id(x).date_id(i).consecutive = RECSET(0)("consecutive")
                        season_id(x).date_id(i).share_type = RECSET(0)("share_type")
                        season_id(x).date_id(i).voucher = RECSET(0)("voucher")
                        season_id(x).date_id(i).days_def = RECSET(0)("days_of_week")
                        season_id(x).date_id(i).wkend_def = RECSET(0)("wkend_def")
                        If Not vb6IsNull(RECSET(0)("pool_code")) Then
                            season_id(x).date_id(i).pool = RECSET(0)("pool_code")
                        Else
                            season_id(x).date_id(i).pool = ""
                        End If
                        If Not vb6IsNull(RECSET(0)("comments")) Then
                            season_id(x).date_id(i).comments = RECSET(0)("comments")
                        Else
                            season_id(x).date_id(i).comments = ""
                        End If
                        If Not vb6IsNull(RECSET(0)("comments2")) Then
                            season_id(x).date_id(i).comments2 = RECSET(0)("comments2")
                        Else
                            season_id(x).date_id(i).comments2 = ""
                        End If
                        If suptype = 1 Then
                            If Not vb6IsNull(RECSET(0)("free_code")) Then
                                season_id(x).date_id(i).free = RECSET(0)("free_code")
                            Else
                                season_id(x).date_id(i).free = ""
                            End If
                        Else
                            season_id(x).date_id(i).free = ""
                        End If
                        newComp = 0
                    End If

                    If newComp = 1 And lastPrice <> RECSET(0)("price_desc") Then
                        j = UBound(season_id(x).comp_id) + 1
                        ReDim Preserve season_id(x).comp_id(j)
                        season_id(x).comp_id(j).counter = j
                        season_id(x).comp_id(j).price_desc = RECSET(0)("price_desc")
                        season_id(x).comp_id(j).quantity = RECSET(0)("price_quantity")
                        season_id(x).comp_id(j).cost_str = RECSET(0)("cost_str")
                        season_id(x).comp_id(j).rate_type = RECSET(0)("rate_type")
                        
                        season_id(x).comp_id(j).actual_flag = RECSET(0)("actual_flag")
                        
                        season_id(x).comp_id(j).cost = RECSET(0)("cost")
                        season_id(x).comp_id(j).tax = RECSET(0)("tax")
                        season_id(x).comp_id(j).GST_net = RECSET(0)("GST_net")
                        
                        season_id(x).comp_id(j).wkend_cost = RECSET(0)("wkend_cost")
                        season_id(x).comp_id(j).wkend_tax = RECSET(0)("wkend_tax")
                        season_id(x).comp_id(j).wkend_GST = RECSET(0)("wkend_GST")
                        If suptype <> 1 Then
                            If Not vb6IsNull(RECSET(0)("free_code")) Then
                                season_id(x).comp_id(j).Duration = RECSET(0)("free_code")
                            Else
                                season_id(x).comp_id(j).Duration = ""
                            End If
                        Else
                            season_id(x).comp_id(j).Duration = ""
                        End If
                    End If
                    lastSeason = RECSET(0)("season_no")
                    lastPrice = RECSET(0)("price_desc")
                    lastBDate = RECSET(0)("start_date")
                    lastEDate = RECSET(0)("end_date")
                    RECSET(0).MoveNext
                Loop
            End If
        Else
            grdDate.row = 0
            grdDate.col = 1
            grdDate.ColSel = grdDate.Cols - 1
            grdDate.clip = clp$
            grdDate.row = 1
            
            grdCost.row = 0
            grdCost.col = 1
            grdCost.ColSel = grdCost.Cols - 1
            grdCost.clip = clp1$
            grdCost.row = 1
        End If
        
        If lstSeason.ListCount > 0 Then
            lstSeason.ListIndex = 0
           Call lstSeason_Click
        End If
        
        Loading = False
        
    End If
    
End Sub
Private Sub Form_Load()

    Loading = True
    gCHANGE = False
    Set Callfrm = Screen.ActiveForm
    
    grdDate.Cols = 11
    grdDate.ColWidth(0) = 0
    grdDate.ColWidth(1) = 1200
    grdDate.ColWidth(2) = 1200
    grdDate.ColWidth(3) = 800
    grdDate.ColWidth(4) = 800
    grdDate.ColWidth(5) = 500
    grdDate.ColWidth(6) = 800
    grdDate.ColWidth(7) = 1600
    grdDate.ColWidth(8) = 500
    grdDate.ColWidth(9) = 1600
    grdDate.ColWidth(10) = 600
    clp$ = "Start Date" & vbTab & "End Date" & vbTab & "Sell Days" & vbTab & "Weekend" & vbTab & "Consec" & vbTab & "Pool Code" & vbTab & "Comments" & vbTab & "Voucher" & vbTab & "Vch Comments" & vbTab & "Share"
    
    grdCost.Cols = 10
    grdCost.ColWidth(0) = 0
    grdCost.ColWidth(1) = 1600
    grdCost.ColWidth(2) = 500
    grdCost.ColWidth(3) = 900
    grdCost.ColWidth(4) = 900
    grdCost.ColWidth(5) = 1000
    clp1$ = "Cost Desc" & vbTab & "Qty" & vbTab & "Cost" & vbTab & "Weekend Cost" & vbTab & "Rate Type" & vbTab & "Tax" & vbTab & "GST" & vbTab & "Wkend Tax" & vbTab & "Wkend GST"
    
    flemnu(0).enabled = False
    btnSel(0).enabled = False
    
    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub grdCost_DblClick()
    If lbl(0).Tag = "I" Or lbl(0).Tag = "S" Then Exit Sub
    If grdCost.TextArray(grdCost.row * grdCost.Cols + 1) = "" Then
        commnu_Click (0)
    Else
        commnu_Click (2)
    End If
End Sub
Private Sub grdCost_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = vbRightButton Then
        If grdCost.row > 0 Then
            PopupMenu mnu(4)
        End If
    End If
End Sub
Private Sub grdDate_DblClick()
    If lbl(0).Tag = "I" Or lbl(0).Tag = "S" Then Exit Sub
    If grdDate.TextArray(grdDate.row * grdDate.Cols + 1) = "" Then
        datmnu_Click (0)
    Else
        datmnu_Click (2)
    End If
End Sub
Private Sub grdDate_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = vbRightButton Then
        If grdDate.row > 0 Then
            PopupMenu mnu(3)
        End If
    End If
End Sub

Private Sub lstSeason_Click()
Dim i       As Integer
Dim j       As Integer
Dim k       As Integer
Dim txtSQL$

    Call CLEARGrid(grdDate, clp$)
    If Loading = True Then
        k = 1
        'k = lstSeason.Tag
        For i = 1 To lstSeason.ListCount - 1
            If Val(mId(lstSeason.List(i), 7)) = Val(lstSeason.Tag) Then
                k = i + 1
                lstSeason.Selected(i) = True
                Exit For
            End If
        Next i
    Else
        k = lstSeason.ListIndex + 1
    End If
    'load date grid
    If UBound(season_id(k).date_id) > 0 Then
        grdDate.Rows = grdDate.FixedRows + UBound(season_id(k).date_id) + 1
        i = 0
        j = 0
        Do Until i = UBound(season_id(k).date_id)
            i = i + 1
            If season_id(k).date_id(i).counter > 0 Then
                j = j + 1
                grdDate.RowData(j) = season_id(k).date_id(i).counter
                grdDate.TextMatrix(j, 1) = Format(season_id(k).date_id(i).begDate, gDateFmt)
                grdDate.TextMatrix(j, 2) = Format(season_id(k).date_id(i).endDate, gDateFmt)
                grdDate.TextMatrix(j, 3) = season_id(k).date_id(i).days_def
                grdDate.TextMatrix(j, 4) = season_id(k).date_id(i).wkend_def
                If season_id(k).date_id(i).consecutive = 1 Then
                    grdDate.TextMatrix(j, 5) = "Y"
                Else
                    grdDate.TextMatrix(j, 5) = "N"
                End If
                grdDate.TextMatrix(j, 6) = season_id(k).date_id(i).pool
                grdDate.TextMatrix(j, 7) = season_id(k).date_id(i).comments
                If season_id(k).date_id(i).voucher = 1 Then
                    grdDate.TextMatrix(j, 8) = "Y"
                Else
                    grdDate.TextMatrix(j, 8) = "N"
                End If
                grdDate.TextMatrix(j, 9) = season_id(k).date_id(i).comments2
                If season_id(k).date_id(i).share_type = 1 Then
                    grdDate.TextMatrix(j, 10) = "Y"
                Else
                    grdDate.TextMatrix(j, 10) = "N"
                End If
            End If
        Loop
    End If

    'load cost grid
    Call CLEARGrid(grdCost, clp1$)
    k = lstSeason.ListIndex + 1
    If UBound(season_id(k).comp_id) > 0 Then
        grdCost.Rows = grdCost.FixedRows + UBound(season_id(k).comp_id) + 1
        i = 0
        j = 0
       
        Do Until i = UBound(season_id(k).comp_id)
            i = i + 1
            If season_id(k).comp_id(i).counter > 0 Then
                j = j + 1
                grdCost.RowData(j) = season_id(k).comp_id(i).counter
                grdCost.TextMatrix(j, 1) = season_id(k).comp_id(i).cost_str
                grdCost.TextMatrix(j, 2) = season_id(k).comp_id(i).quantity
                grdCost.TextMatrix(j, 3) = Format(season_id(k).comp_id(i).cost, "###0.00;-###0.00")
                grdCost.TextMatrix(j, 4) = Format(season_id(k).comp_id(i).wkend_cost, "###0.00;-###0.00")
                If season_id(k).comp_id(i).rate_type = 1 Then
                    grdCost.TextMatrix(j, 5) = "Per Day"
                Else
                    grdCost.TextMatrix(j, 5) = "Per Duration"
                End If
                grdCost.TextMatrix(j, 6) = Format(season_id(k).comp_id(i).tax, "###0.00;-###0.00")
                grdCost.TextMatrix(j, 7) = Format(season_id(k).comp_id(i).GST_net, "###0.00;-###0.00")
                grdCost.TextMatrix(j, 8) = Format(season_id(k).comp_id(i).wkend_tax, "###0.00;-###0.00")
                grdCost.TextMatrix(j, 9) = Format(season_id(k).comp_id(i).wkend_GST, "###0.00;-###0.00")
            End If
        Loop
    End If
    
End Sub
Private Sub lstSeason_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = vbRightButton Then
        PopupMenu mnu(2)
    End If
End Sub
Private Sub lstSup_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = vbRightButton Then
        PopupMenu mnu(1)
    End If
End Sub
Private Sub seamnu_Click(Index As Integer)
Dim txtSQL$
Dim sea$
Dim i           As Integer
Dim x           As Integer
Dim lastSeason  As Integer
Dim lastBDate   As Date
Dim lastEDate   As Date
                
    Select Case Index
    Case 0:     'Add Season
        If lstSeason.ListCount > 0 Then
            lstSeason.AddItem "Season " & Val(lstSeason.ListCount + 1)
        Else
            lstSeason.AddItem "Season 1"
        End If
        ReDim Preserve season_id(lstSeason.ListCount)
        ReDim season_id(lstSeason.ListCount).date_id(0)
        ReDim season_id(lstSeason.ListCount).comp_id(0)
        lstSeason.ListIndex = lstSeason.ListCount - 1
        If gMODIFY Then
            season_id(lstSeason.ListIndex + 1).new_season = 1
            If cmbGuest.ItemData(cmbGuest.ListIndex) = 1 Then
                Nseason = 1
                'Only Set New Season Flag = True when Adding a Season for the Twin
            End If
        End If
        
    Case 1:     'Remove Season
        If MsgBox("Are you sure you want to Remove " & lstSeason.List(lstSeason.ListIndex) & " ?", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If
        
        For i = lstSeason.ListIndex + 1 To lstSeason.ListCount - 1
            season_id(i) = season_id(i + 1)
        Next i
        ReDim Preserve season_id(UBound(season_id) - 1)
        lstSeason.RemoveItem lstSeason.ListIndex
             
        If lstSeason.ListCount > 0 Then
            lstSeason.ListIndex = 0
        End If
        
        flemnu(0).enabled = True
        btnSel(0).enabled = True
    
    Case 2:     'Dash
    
    Case 3:     'Copy Seasons
'        If lstSeason.ListCount > 0 Then
'            If MsgBox("Copying Seasons will erase any existing data you have currently entered.  Are you sure you wish to continue?", vbYesNo, getapptitle) = vbNo Then Exit Sub
'        End If

        LoadVBForm frmAddConSea
        frmAddConSea.Tag = Me.Tag
        frmAddConSea.lbl(0).Tag = suptype
        frmAddConSea.Show vbModal

        If Val(lstSeason.Tag) = 1 Then
            sea$ = ""
            For i = 0 To frmAddConSea.lstSea.ListCount - 1
                If frmAddConSea.lstSea.Selected(i) = True Then
                    If Len(sea$) <= 0 Then
                        sea$ = frmAddConSea.lstSea.ItemData(i)
                    Else
                        sea$ = sea$ & ", " & frmAddConSea.lstSea.ItemData(i)
                    End If
                End If
            Next i
            
            txtSQL$ = "SELECT DISTINCT season_no, start_date, end_date, consecutive, voucher, free_code, pool_code, comments, comments2, days_of_week, max_child_age, price_desc, price_quantity, cost, wkend_cost, wkend_def, rate_type, share_type FROM contract_detail WHERE "
            txtSQL$ = txtSQL$ & " contract_id = " & Me.Tag & " AND supplier_id = " & frmAddConSea.cmbSup.ItemData(frmAddConSea.cmbSup.ListIndex) & " AND guest_config_id = " & frmAddConSea.cmbGuest.ItemData(frmAddConSea.cmbGuest.ListIndex) & " AND room_type_id = " & frmAddConSea.cmb1.ItemData(frmAddConSea.cmb1.ListIndex) & " AND code1 = " & frmAddConSea.cmb2.ItemData(frmAddConSea.cmb2.ListIndex) & " AND min_config = " & Split(frmAddConSea.cmbM.Text, "-")(0) & " AND max_config = " & Split(frmAddConSea.cmbM.Text, "-")(1) & " AND season_no IN (" & sea$ & ")"
            txtSQL$ = txtSQL$ & " ORDER BY season_no, start_date"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                txtItem(3).Text = RECSET(0)("max_child_age")
                i = 0
                lastSeason = 0
                lastBDate = "1/1/1900"
                lastEDate = "1/1/1900"
                Do Until RECSET(0).EOF
                    If lastSeason <> RECSET(0)("season_no") Then
                        lstSeason.AddItem "Season " & RECSET(0)("season_no")
                        x = UBound(season_id) + 1
                        ReDim Preserve season_id(x)
                        ReDim season_id(x).comp_id(0)
                        ReDim season_id(x).date_id(0)
                        season_id(x).new_season = 0
                    End If

                    If Format(lastBDate, gDateFmt) <> Format(RECSET(0)("start_date"), gDateFmt) Or Format(lastEDate, gDateFmt) <> Format(RECSET(0)("end_date"), gDateFmt) Then
                        i = UBound(season_id(x).date_id) + 1
                        ReDim Preserve season_id(x).date_id(i)
                        season_id(x).date_id(i).counter = i
                        season_id(x).date_id(i).begDate = Format(RECSET(0)("start_date"), gDateFmt)
                        season_id(x).date_id(i).endDate = Format(RECSET(0)("end_date"), gDateFmt)
                        season_id(x).date_id(i).consecutive = RECSET(0)("consecutive")
                        season_id(x).date_id(i).share_type = 0      'RECSET(0)("share_type")...as per mod #1445
                        season_id(x).date_id(i).voucher = RECSET(0)("voucher")
                        season_id(x).date_id(i).days_def = RECSET(0)("days_of_week")
                        season_id(x).date_id(i).wkend_def = RECSET(0)("wkend_def")
                        season_id(x).date_id(i).free = RECSET(0)("free_code")
                        If Not vb6IsNull(RECSET(0)("pool_code")) Then
                            season_id(x).date_id(i).pool = RECSET(0)("pool_code")
                        Else
                            season_id(x).date_id(i).pool = ""
                        End If
                        If Not vb6IsNull(RECSET(0)("comments")) Then
                            season_id(x).date_id(i).comments = Trim$(RECSET(0)("comments"))
                        Else
                            season_id(x).date_id(i).comments = ""
                        End If
                        If Not vb6IsNull(RECSET(0)("comments2")) Then
                            season_id(x).date_id(i).comments2 = Trim$(RECSET(0)("comments2"))
                        Else
                            season_id(x).date_id(i).comments2 = ""
                        End If
                    End If

                    lastSeason = RECSET(0)("season_no")
                    lastBDate = RECSET(0)("start_date")
                    lastEDate = RECSET(0)("end_date")
                    RECSET(0).MoveNext
                Loop
            End If
            If lstSeason.ListCount > 0 Then
                'Default to correct season
                lstSeason.ListIndex = lstSeason.ListCount - 1
            End If
            Unload frmAddConSea
            Set frmAddConSea = Nothing
        End If
        
    End Select
    
End Sub

Private Sub supmnu_Click(Index As Integer)
Dim txtSQL$

    Select Case Index
    Case 0:     'Add Supplier
        gCHANGE = False
        LoadVBForm frmFindRefSel
        frmFindRefSel.Tag = Me.Tag
        frmFindRefSel.optRef(0).enabled = False
        frmFindRefSel.optRef(1).Value = True
        frmFindRefSel.Show vbModal
        If gCHANGE Then
            If frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.row) > 0 Then
                frmFindRefSel.grdRef.col = 1
                If InStr(frmFindRefSel.grdRef.Text, ",") > 0 Then
                    lstSup.AddItem Left$(frmFindRefSel.grdRef.Text, InStr(frmFindRefSel.grdRef.Text, ",") - 1)
                    lstSup.ItemData(lstSup.NewIndex) = frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.row)
                Else
                    lstSup.AddItem frmFindRefSel.grdRef.Text
                    lstSup.ItemData(lstSup.NewIndex) = Val(frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.row))
                End If
                flemnu(0).enabled = True
                btnSel(0).enabled = True
            End If
            Unload frmFindRefSel
            Set frmFindRefSel = Nothing
            txtSQL$ = "SELECT contract.city_id as con_city, supplier.city_id AS sup_city FROM contract, supplier WHERE contract_id = " & Me.Tag & " AND supplier_id = " & lstSup.ItemData(lstSup.NewIndex)
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                If RECSET(0)("con_city") <> RECSET(0)("sup_city") Then
                    Call MsgBox("Supplier's city does not match the city for the contract.", vbExclamation, GetAppTitle)
                End If
            End If
        End If
            
    Case 1:     'Delete Supplier
        If lstSup.ListIndex < 0 Then Exit Sub
                
        lstSup.RemoveItem lstSup.ListIndex
        
        flemnu(0).enabled = True
        btnSel(0).enabled = True
    
    Case 2:     'Dash
    
    Case 3:     'Required
        If Right$(lstSup.List(lstSup.ListIndex), 5) <> "(Req)" Then
            lstSup.List(lstSup.ListIndex) = lstSup.List(lstSup.ListIndex) & " (Req)"
        End If
        
    Case 4:     'UnTag
        If Right$(lstSup.List(lstSup.ListIndex), 5) = "(Req)" Then
            lstSup.List(lstSup.ListIndex) = Left$(lstSup.List(lstSup.ListIndex), Len(lstSup.List(lstSup.ListIndex)) - 5)
        End If
        
    End Select
    
End Sub
Private Sub txtitem_Change(Index As Integer)
    If Loading Then Exit Sub
    flemnu(0).enabled = True
    btnSel(0).enabled = True
End Sub
Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)
    Select Case Index
        Case 0, 1, 3
            KeyAscii = cv.IntChar(KeyAscii)
    End Select
End Sub
Private Sub txtItem_LostFocus(Index As Integer)

    If Loading Then Exit Sub
    
    If Len(Trim$(txtItem(3).Text)) < 1 Then
        If Not IsNumeric(Trim$(txtItem(3).Text)) Then
            Call MsgBox("Enter Numeric Values Only.", vbExclamation, GetAppTitle)
            txtItem(3).SetFocus
            Exit Sub
        End If
    End If
    
End Sub

Private Sub PriceAudit()
Dim txtSQL$
 
    If Val(lstSup.Tag) <> lstSup.ItemData(lstSup.ListIndex) _
        Or Val(cmbGuest.Tag) <> cmbGuest.ItemData(cmbGuest.ListIndex) _
        Or Val(cmbRoom.Tag) <> cmbRoom.ItemData(cmbRoom.ListIndex) _
        Or Val(cmbBoard.Tag) <> cmbBoard.ItemData(cmbBoard.ListIndex) _
        Or Val(txtItem(0).Tag) <> Val(txtItem(0).Text) Then
            txtSQL = "SELECT * FROM contract_price WHERE contract_id=" & Me.Tag & " AND Supplier_id = " & Val(lstSup.Tag) _
                   & " AND guest_config_id = " & Val(cmbGuest.Tag) & " And room_type_id = " & Val(cmbRoom.Tag) & " And code1 = " & Val(cmbBoard.Tag) _
                   & " AND min_config = " & Val(txtItem(0).Tag)
            If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
                txtSQL = "UPDATE contract_price set supplier_id=" & lstSup.ItemData(lstSup.ListIndex) _
                       & " , guest_config_id=" & cmbGuest.ItemData(cmbGuest.ListIndex) _
                       & " , room_type_id=" & cmbRoom.ItemData(cmbRoom.ListIndex) _
                       & " , code1=" & cmbBoard.ItemData(cmbBoard.ListIndex) _
                       & ", min_config=" & Val(txtItem(0).Text) _
                       & " WHERE contract_id=" & Val(Me.Tag) & " AND Supplier_id=" & Val(lstSup.Tag) _
                       & " AND guest_config_id = " & Val(cmbGuest.Tag) & " And room_type_id = " & cmbRoom.Tag & " And code1 = " & Val(cmbBoard.Tag) _
                       & "  AND  min_config = " & Val(txtItem(0).Tag)
                If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                    Exit Sub
                End If
            End If
    End If
    
End Sub

