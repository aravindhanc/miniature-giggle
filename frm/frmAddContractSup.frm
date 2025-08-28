VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmAddContractSup 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Supplier Contract "
   ClientHeight    =   5730
   ClientLeft      =   45
   ClientTop       =   615
   ClientWidth     =   8790
   Icon            =   "frmAddContractSup.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5730
   ScaleWidth      =   8790
   ShowInTaskbar   =   0   'False
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   510
      Left            =   0
      ScaleHeight     =   510
      ScaleWidth      =   8790
      TabIndex        =   22
      Top             =   5220
      Width           =   8790
      Begin VB.CommandButton btnsel 
         Caption         =   "Save"
         Height          =   312
         Index           =   0
         Left            =   5880
         Style           =   1  'Graphical
         TabIndex        =   19
         Top             =   90
         Width           =   1215
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "Cancel"
         Height          =   312
         Index           =   2
         Left            =   7320
         Style           =   1  'Graphical
         TabIndex        =   20
         Top             =   90
         Width           =   1215
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "Help"
         Height          =   312
         Index           =   1
         Left            =   240
         Style           =   1  'Graphical
         TabIndex        =   21
         Top             =   90
         Width           =   1215
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00FFFFFF&
         Index           =   2
         X1              =   0
         X2              =   8880
         Y1              =   15
         Y2              =   15
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00808080&
         Index           =   3
         X1              =   0
         X2              =   8880
         Y1              =   0
         Y2              =   0
      End
   End
   Begin VB.ListBox lstSup 
      Height          =   1230
      Left            =   120
      TabIndex        =   1
      Top             =   360
      Width           =   3255
   End
   Begin VB.TextBox txtItem 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   1
      Left            =   5520
      TabIndex        =   10
      Text            =   "99"
      Top             =   1320
      Width           =   375
   End
   Begin VB.TextBox txtItem 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   0
      Left            =   5040
      TabIndex        =   9
      Text            =   "1"
      Top             =   1320
      Width           =   375
   End
   Begin VB.TextBox txtItem 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   3
      Left            =   8280
      TabIndex        =   12
      Text            =   "0"
      Top             =   1320
      Width           =   375
   End
   Begin VB.ListBox lstSeason 
      BackColor       =   &H00C0C0C0&
      ForeColor       =   &H00C00000&
      Height          =   2790
      Left            =   120
      TabIndex        =   14
      Top             =   2160
      Width           =   1095
   End
   Begin MSFlexGridLib.MSFlexGrid grdPrice 
      Height          =   1155
      Left            =   1440
      TabIndex        =   18
      Top             =   3840
      Width           =   7215
      _ExtentX        =   12726
      _ExtentY        =   2037
      _Version        =   393216
      WordWrap        =   -1  'True
   End
   Begin VB.ComboBox cmbGuest 
      Height          =   315
      Left            =   5040
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   240
      Width           =   3615
   End
   Begin VB.ComboBox cmbRoom 
      Height          =   315
      Left            =   5040
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   600
      Width           =   3615
   End
   Begin VB.ComboBox cmbBoard 
      Height          =   315
      Left            =   5040
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   960
      Width           =   3615
   End
   Begin MSFlexGridLib.MSFlexGrid grdDate 
      Height          =   1425
      Left            =   1440
      TabIndex        =   16
      Top             =   2160
      Width           =   7215
      _ExtentX        =   12726
      _ExtentY        =   2514
      _Version        =   393216
      WordWrap        =   -1  'True
      AllowUserResizing=   3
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
   Begin VB.Line Line2 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   120
      X2              =   8640
      Y1              =   1815
      Y2              =   1815
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   120
      X2              =   8640
      Y1              =   1800
      Y2              =   1800
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Min/Max:"
      Height          =   255
      Index           =   4
      Left            =   3720
      TabIndex        =   8
      Top             =   1320
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Max Child Age:"
      Height          =   255
      Index           =   7
      Left            =   7080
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
      Top             =   1920
      Width           =   1095
   End
   Begin VB.Label lbl 
      Caption         =   "Date Ranges:"
      Height          =   255
      Index           =   3
      Left            =   1440
      TabIndex        =   15
      Top             =   1920
      Width           =   1575
   End
   Begin VB.Label lbl 
      Caption         =   "Pricing Components:"
      Height          =   255
      Index           =   9
      Left            =   1440
      TabIndex        =   17
      Top             =   3600
      Width           =   1575
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Guest Configuration:"
      Height          =   255
      Index           =   0
      Left            =   3480
      TabIndex        =   2
      Top             =   240
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Category &1:"
      Height          =   255
      Index           =   1
      Left            =   3720
      TabIndex        =   4
      Top             =   600
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Category &2:"
      Height          =   255
      Index           =   2
      Left            =   3720
      TabIndex        =   6
      Top             =   960
      Width           =   1215
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   0
      X2              =   8760
      Y1              =   15
      Y2              =   15
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   8760
      Y1              =   0
      Y2              =   0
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
      Caption         =   "&Components"
      Index           =   4
      Begin VB.Menu commnu 
         Caption         =   "&Add Price Component ..."
         Index           =   0
      End
      Begin VB.Menu commnu 
         Caption         =   "&Remove Price Component"
         Index           =   1
      End
      Begin VB.Menu commnu 
         Caption         =   "&Modify Price Component ..."
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Help"
      Index           =   5
      Begin VB.Menu hlpmnu 
         Caption         =   "&Contents"
         Index           =   0
      End
      Begin VB.Menu hlpmnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu hlpmnu 
         Caption         =   "&About ..."
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmAddContractSup"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Integer
Dim Nseason As Integer
Dim clp1$, clp2$

Private Type compType
    counter As Integer
    price_desc As Integer
    quantity As Integer
    cost As Currency
    tax As Currency
    GST_net As Currency
    wkend_def As String
    wkend_cost As Currency
    wkend_tax As Currency
    wkend_GST As Currency
    rate_type As Integer
    duration As String
End Type

Private Type dateType
    counter As Integer
    begDate As Date
    endDate As Date
    consecutive As Byte
    days_def As String
    voucher As Integer
    pool As String
    comments As String
    comments2 As String
    free As String
End Type

Private Type seasonType
    comp_id() As compType
    date_id() As dateType
    new_season As Integer
End Type

Private season_id() As seasonType

Private Sub btnsel_Click(Index As Integer)

    flemnu_Click (Index)
    
End Sub

Private Sub cmbBoard_Click()

    If Loading Then Exit Sub
    
    btnsel(0).Enabled = True
    flemnu(0).Enabled = True
    
End Sub


Private Sub cmbGuest_Click()

    If Loading Then Exit Sub
    
    btnsel(0).Enabled = True
    flemnu(0).Enabled = True
    
End Sub


Private Sub cmbRoom_Click()

    If Loading Then Exit Sub
    
    btnsel(0).Enabled = True
    flemnu(0).Enabled = True
    
End Sub

Private Sub commnu_Click(Index As Integer)
Dim txtSQL$, wkend$
Dim dbl, wknd As Double
Dim begDate, endDate As Date
Dim i, j, k, l As Integer

    Select Case Index
    Case 0:     'Add Component
        If lstSeason.ListIndex < 0 Then Exit Sub
        
        gCHANGEITEM = False
        gDETAILMOD = False
        i = lstSeason.ListIndex + 1
        If UBound(season_id(i).date_id) <= 0 Then
            Call MsgBox("You must first enter a date range.", vbExclamation, "Please")
            Exit Sub
        End If
        Load frmAddContractCost1
        frmAddContractCost1.Caption = "Add " & frmAddContractCost1.Caption & " [" & cmbGuest.Text & "]"
        frmAddContractCost1.txtSeason.Text = i
        frmAddContractCost1.txtItem(6).Text = season_id(i).date_id(grdDate.RowData(grdDate.Row)).markup
        frmAddContractCost1.Show vbModal
        
        If gCHANGEITEM Then
            For k = 0 To 6
                If frmAddContractCost1.chkWkend(k).Value = 1 Then
                    wkend = wkend & frmAddContractCost1.chkWkend(k).Tag
                Else
                    wkend = wkend & "-"
                End If
            Next k
            
            j = UBound(season_id(i).comp_id) + 1
            ReDim Preserve season_id(i).comp_id(j)
            season_id(i).comp_id(j).counter = j
            season_id(i).comp_id(j).price_desc = frmAddContractCost1.cmbDesc.ItemData(frmAddContractCost1.cmbDesc.ListIndex)
            season_id(i).comp_id(j).quantity = Val(frmAddContractCost1.txtItem(0).Text)
            season_id(i).comp_id(j).cost = Val(frmAddContractCost1.txtItem(1).Text)
            season_id(i).comp_id(j).tax = Val(frmAddContractCost1.txtItem(2).Text)
            season_id(i).comp_id(j).GST_net = Val(frmAddContractCost1.txtItem(3).Text)
            season_id(i).comp_id(j).wkend_def = wkend
            season_id(i).comp_id(j).wkend_cost = Val(frmAddContractCost1.txtItem(4).Text)
            season_id(i).comp_id(j).wkend_tax = Val(frmAddContractCost1.txtItem(5).Text)
            season_id(i).comp_id(j).wkend_GST = Val(frmAddContractCost1.txtItem(6).Text)
            season_id(i).comp_id(j).rate_type = frmAddContractCost1.cmbRate.ListIndex + 1
            If lbl(3).Tag = 5 And frmAddContractCost1.cmbRate.ListIndex = 1 Then
                season_id(i).comp_id(j).duration = Val(frmAddContractCost1.txtItem(11).Text)
            Else
                season_id(i).comp_id(j).duration = ""
            End If
            
            Unload frmAddContractCost1
            Call lstSeason_Click
            
            flemnu(0).Enabled = True
            btnsel(0).Enabled = True
        End If
        
    Case 1:     'Delete Component
        If lstSeason.ListIndex < 0 Then Exit Sub
        
        grdPrice.Col = 1
        grdPrice.Row = grdPrice.RowSel
        If Len(grdPrice.Text) < 1 Or grdPrice.Row = 0 Then Exit Sub
        
        If MsgBox("Are you sure you want to Delete this Price Component", vbYesNo, "Confirm") = vbNo Then
            Exit Sub
        End If
        i = lstSeason.ListIndex + 1
        season_id(i).comp_id(grdPrice.RowData(grdPrice.Row)).counter = 0
        
        Call lstSeason_Click
        
        flemnu(0).Enabled = True
        btnsel(0).Enabled = True
        
    Case 2:     'Modify Component
        If lstSeason.ListIndex < 0 Then Exit Sub
        
        gCHANGEITEM = False
        gDETAILMOD = True
        i = lstSeason.ListIndex + 1
        If grdPrice.Row > UBound(season_id(i).comp_id) Then Exit Sub
        
        j = season_id(i).comp_id(grdPrice.RowData(grdPrice.Row)).counter
        Load frmAddContractCost1
        frmAddContractCost1.Caption = "Modify " & frmAddContractCost1.Caption & " [" & cmbGuest.Text & "]"
        frmAddContractCost1.Tag = lbl(3).Tag
        frmAddContractCost1.txtSeason.Text = i
        frmAddContractCost1.txtItem(6).Text = season_id(i).date_id(grdDate.RowData(grdDate.Row)).markup
        If Len(Trim(season_id(i).comp_id(j).duration)) > 0 Then
            frmAddContractCost1.txtItem(11).Text = season_id(i).comp_id(j).duration
        Else
            frmAddContractCost1.txtItem(11).Text = ""
        End If
        
        frmAddContractCost1.lbl(2).Tag = season_id(i).comp_id(j).price_desc
        frmAddContractCost1.txtItem(0).Text = Val(season_id(i).comp_id(j).quantity)
        frmAddContractCost1.txtItem(1).Text = Format(season_id(i).comp_id(j).cost, "###0.00;-###0.00")
        frmAddContractCost1.txtItem(2).Text = Format(season_id(i).comp_id(j).tax, "###0.00;-###0.00")
        frmAddContractCost1.txtItem(3).Text = Format(season_id(i).comp_id(j).GST_net, "###0.00;-###0.00")
        For l = 1 To 7
            If Mid(season_id(i).comp_id(j).wkend_def, l, 1) <> "-" Then
                frmAddContractCost1.chkWkend(l - 1).Value = vbChecked
            End If
        Next i
        frmAddContractCost1.txtItem(4).Text = Format(season_id(i).comp_id(j).wkend_cost, "###0.00;-###0.00")
        frmAddContractCost1.txtItem(5).Text = Format(season_id(i).comp_id(j).wkend_tax, "###0.00;-###0.00")
        frmAddContractCost1.txtItem(6).Text = Format(season_id(i).comp_id(j).wkend_GST, "###0.00;-###0.00")
        frmAddContractCost1.cmbRate.Tag = season_id(i).comp_id(j).rate_type - 1
        frmAddContractCost1.Show vbModal
        
        If gCHANGEITEM Then
            For l = 0 To 6
                If frmAddContractCost1.chkWkend(l).Value = 1 Then
                    wkend = wkend & frmAddContractCost1.chkWkend(l).Tag
                Else
                    wkend = wkend & "-"
                End If
            Next l
                    
            season_id(i).comp_id(j).price_desc = frmAddContractCost1.cmbDesc.ItemData(frmAddContractCost1.cmbDesc.ListIndex)
            season_id(i).comp_id(j).quantity = Val(frmAddContractCost1.txtItem(0).Text)
            season_id(i).comp_id(j).price_desc = frmAddContractCost1.cmbDesc.ItemData(frmAddContractCost1.cmbDesc.ListIndex)
            season_id(i).comp_id(j).quantity = Val(frmAddContractCost1.txtItem(0).Text)
            season_id(i).comp_id(j).cost = Val(frmAddContractCost1.txtItem(1).Text)
            season_id(i).comp_id(j).tax = Val(frmAddContractCost1.txtItem(2).Text)
            season_id(i).comp_id(j).GST_net = Val(frmAddContractCost1.txtItem(3).Text)
            season_id(i).comp_id(j).wkend_def = wkend
            season_id(i).comp_id(j).wkend_cost = Val(frmAddContractCost1.txtItem(4).Text)
            season_id(i).comp_id(j).wkend_tax = Val(frmAddContractCost1.txtItem(5).Text)
            season_id(i).comp_id(j).wkend_GST = Val(frmAddContractCost1.txtItem(6).Text)
            season_id(i).comp_id(j).rate_type = frmAddContractCost1.cmbRate.ListIndex + 1
            If lbl(3).Tag = 5 And frmAddContractCost1.cmbRate.ListIndex = 1 Then
                season_id(i).comp_id(j).duration = Val(frmAddContractCost1.txtItem(11).Text)
            Else
                season_id(i).comp_id(j).duration = ""
            End If
            Unload frmAddContractCost1
            
            Call lstSeason_Click
            flemnu(0).Enabled = True
            btnsel(0).Enabled = True
        End If
        
    End Select
    
End Sub

Private Sub datmnu_Click(Index As Integer)
Dim i, l, j, k As Integer
Dim selldat As String
Dim txtSQL$
    
    Select Case Index
    Case 0:     'Add Date Range
        gCHANGEITEM = False
        If lstSeason.ListIndex < 0 Then Exit Sub
        If grdDate.Row = 0 Then Exit Sub
        i = lstSeason.ListIndex + 1
        Load frmAddContractCost2
        frmAddContractCost2.Caption = "Add " & frmAddContractCost2.Caption
        If lbl(3).Tag = 1 Then
            frmAddContractCost2.Frame2.Enabled = True
        Else
            frmAddContractCost2.Frame2.Enabled = False
        End If
        frmAddContractCost2.Tag = Me.Tag
        If grdDate.RowData(grdDate.Row - 1) > 0 Then
            grdDate.Col = 1
            grdDate.Row = grdDate.RowSel - 1
            If grdDate.Text <> "" Then
                If Trim(season_id(i).date_id(grdDate.RowData(grdDate.Row)).pool) = "FREESALE" Then
                    frmAddContractCost2.optAllot(0).Value = True
                ElseIf Trim(season_id(i).date_id(grdDate.RowData(grdDate.Row)).pool) = "ONREQUEST" Then
                    frmAddContractCost2.optAllot(1).Value = True
                Else
                    frmAddContractCost2.optAllot(2).Value = True
                End If
                frmAddContractCost2.txtItem(5).Text = season_id(i).date_id(grdDate.RowData(grdDate.Row)).pool
                frmAddContractCost2.txtItem(6).Text = season_id(i).date_id(grdDate.RowData(grdDate.Row)).comments2
                frmAddContractCost2.txtItem(7).Text = season_id(i).date_id(grdDate.RowData(grdDate.Row)).comments
                If lbl(3).Tag = 1 Then
                    If Len(Trim(season_id(i).date_id(grdDate.RowData(grdDate.Row)).free)) > 0 Then
                        frmAddContractCost2.txtItem(8).Text = Val(Mid(Trim(season_id(i).date_id(grdDate.RowData(grdDate.Row)).free), 5, 2))
                        frmAddContractCost2.txtItem(9).Text = Val(Mid(Trim(season_id(i).date_id(grdDate.RowData(grdDate.Row)).free), 3, 2))
                    End If
                End If
                frmAddContractCost2.chkVouch.Value = season_id(i).date_id(grdDate.RowData(grdDate.Row)).voucher
            Else
                txtSQL$ = "SELECT description FROM contract WHERE contract_id = " & Me.Tag
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    frmAddContractCost2.txtItem(6).Text = "Contract [" & RECSET(0)("description") & "]"
                End If
            End If
        Else
            txtSQL$ = "SELECT description FROM contract WHERE contract_id = " & Me.Tag
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                frmAddContractCost2.txtItem(6).Text = "Contract [" & RECSET(0)("description") & "]"
            End If
        End If
        frmAddContractCost2.Show vbModal
        
        If gCHANGEITEM Then
            k = UBound(season_id(i).date_id) + 1
            ReDim Preserve season_id(i).date_id(k)
            season_id(i).date_id(k).counter = k
            season_id(i).date_id(k).begDate = frmAddContractCost2.dtItem(0).Value
            season_id(i).date_id(k).endDate = frmAddContractCost2.dtItem(1).Value
            season_id(i).date_id(k).pool = frmAddContractCost2.txtItem(5).Text
            season_id(i).date_id(k).comments2 = frmAddContractCost2.txtItem(6).Text
            season_id(i).date_id(k).comments = frmAddContractCost2.txtItem(7).Text
            season_id(i).date_id(k).consecutive = frmAddContractCost2.chkCon.Value
            season_id(i).date_id(k).voucher = frmAddContractCost2.chkVouch.Value
            For l = 0 To 6
                If frmAddContractCost2.chkselldate(l).Value = 1 Then
                    selldat = selldat & frmAddContractCost2.chkselldate(l).Tag
                Else
                    selldat = selldat & "-"
                End If
            Next l
            
            If lbl(3).Tag = 1 And CInt(frmAddContractCost2.txtItem(9).Text) > 0 Then
                season_id(i).date_id(k).free = "FR" & Format(frmAddContractCost2.txtItem(9).Text, "00") & Format(frmAddContractCost2.txtItem(8).Text, "00")
            Else
                season_id(i).date_id(k).free = ""
            End If
            season_id(i).date_id(k).days_def = selldat
            lstSeason.ListIndex = i - 1
            lstSeason_Click
            Unload frmAddContractCost2
    
            flemnu(0).Enabled = True
            btnsel(0).Enabled = True
        End If
        
    Case 1:     'Delete Date Range
        If lstSeason.ListIndex < 0 Then Exit Sub
        
        If grdDate.Row < grdDate.FixedRows + grdDate.Row Then
            If MsgBox("Are you sure you want to Delete this Date Range", vbYesNo, "Confirm") = vbNo Then
                Exit Sub
            End If
            season_id(lstSeason.ListIndex + 1).date_id(grdDate.RowData(grdDate.Row)).counter = 0
            lstSeason_Click
            
            flemnu(0).Enabled = True
            btnsel(0).Enabled = True
        End If
        
    Case 2:     'Modify Date Range
        If lstSeason.ListIndex < 0 Then Exit Sub
        
        gCHANGEITEM = False
        gDETAILMOD = True
        
        Load frmAddContractCost2
        frmAddContractCost2.Caption = "Modify " & frmAddContractCost2.Caption
        If lbl(3).Tag = 1 Then
            frmAddContractCost2.Frame2.Enabled = True
        Else
            frmAddContractCost2.Frame2.Enabled = False
        End If
        frmAddContractCost2.Tag = Me.Tag
        i = lstSeason.ListIndex + 1
        j = season_id(i).date_id(grdDate.RowData(grdDate.Row)).counter
        frmAddContractCost2.dtItem(0).Value = Format(season_id(i).date_id(j).begDate, gDateFmt)
        frmAddContractCost2.dtItem(1).Value = Format(season_id(i).date_id(j).endDate, gDateFmt)
        If Trim(season_id(i).date_id(grdDate.RowData(grdDate.Row)).pool) = "FREESALE" Then
            frmAddContractCost2.optAllot(0).Value = True
        ElseIf Trim(season_id(i).date_id(grdDate.RowData(grdDate.Row)).pool) = "ONREQUEST" Then
            frmAddContractCost2.optAllot(1).Value = True
        Else
            frmAddContractCost2.optAllot(2).Value = True
        End If
        frmAddContractCost2.txtItem(5).Text = season_id(i).date_id(j).pool
        frmAddContractCost2.txtItem(6).Text = season_id(i).date_id(j).comments2
        frmAddContractCost2.txtItem(7).Text = season_id(i).date_id(j).comments
        frmAddContractCost2.chkCon.Value = season_id(i).date_id(j).consecutive
        frmAddContractCost2.chkVouch.Value = season_id(i).date_id(j).voucher
        frmAddContractCost2.lbl(0).Tag = season_id(i).date_id(j).days_def
        If lbl(3).Tag = 1 Then
            frmAddContractCost2.Frame2.Enabled = True
            If Len(Trim(season_id(i).date_id(grdDate.RowData(grdDate.Row)).free)) > 0 Then
                frmAddContractCost2.txtItem(8).Text = Val(Mid(Trim(season_id(i).date_id(grdDate.RowData(grdDate.Row)).free), 5, 2))
                frmAddContractCost2.txtItem(9).Text = Val(Mid(Trim(season_id(i).date_id(grdDate.RowData(grdDate.Row)).free), 3, 2))
            End If
        Else
            frmAddContractCost2.Frame2.Enabled = False
        End If
        frmAddContractCost2.Show vbModal
        
        If gCHANGEITEM Then
            season_id(i).date_id(j).begDate = frmAddContractCost2.dtItem(0).Value
            season_id(i).date_id(j).endDate = frmAddContractCost2.dtItem(1).Value
            season_id(i).date_id(j).pool = frmAddContractCost2.txtItem(5).Text
            season_id(i).date_id(j).comments2 = frmAddContractCost2.txtItem(6).Text
            season_id(i).date_id(j).comments = frmAddContractCost2.txtItem(7).Text
            season_id(i).date_id(j).consecutive = frmAddContractCost2.chkCon.Value
            season_id(i).date_id(j).voucher = frmAddContractCost2.chkVouch.Value
            For l = 0 To 6
                If frmAddContractCost2.chkselldate(l).Value = 1 Then
                    selldat = selldat & frmAddContractCost2.chkselldate(l).Tag
                Else
                    selldat = selldat & "-"
                End If
            Next l
            If lbl(3).Tag = 1 And CInt(frmAddContractCost2.txtItem(9).Text) > 0 Then
                season_id(i).date_id(j).free = "FR" & Format(frmAddContractCost2.txtItem(9).Text, "00") & Format(frmAddContractCost2.txtItem(8).Text, "00")
            Else
                season_id(i).date_id(j).free = ""
            End If
            season_id(i).date_id(j).days_def = selldat
            lstSeason.ListIndex = i - 1
            lstSeason_Click
            
            Unload frmAddContractCost2
            
            flemnu(0).Enabled = True
            btnsel(0).Enabled = True
        End If
    End Select
    
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$
Dim i, j, k, l As Integer
Dim txtSupp As String
Dim inSeason As Integer

    Select Case Index
    Case 0:     'Save
        Screen.MousePointer = vbHourglass
        txtSQL$ = "SELECT DISTINCT status1 FROM contract WHERE contract_id = " & Me.Tag
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            If RECSET(0)("status1") = "S" Or RECSET(0)("status1") = "I" Then
                Call MsgBox("This contract is On Sale.  It can not be modified.", vbExclamation, "Warning...")
                Screen.MousePointer = vbDefault
                Exit Sub
            End If
        End If
        If lstSeason.ListCount <= 0 Then
            Call MsgBox("No Seasons have been Entered for this Guest Configuration.", vbExclamation, "Warning...")
            Screen.MousePointer = vbDefault
            Exit Sub
        End If
        If lstSup.ListCount <= 0 Then
            Call MsgBox("You must select a Supplier before saving.", vbExclamation, "Warning...")
            Screen.MousePointer = vbDefault
            Exit Sub
        End If
        If Not IsNumeric(txtItem(0).Text) Then
            Call MsgBox("The min must be filled out with a number.", vbExclamation, "Warning...")
            Screen.MousePointer = vbDefault
            Exit Sub
        End If
        If Not IsNumeric(txtItem(1).Text) Then
            Call MsgBox("The max must be filled out with a number.", vbExclamation, "Warning...")
            Screen.MousePointer = vbDefault
            Exit Sub
        End If
        If Val(txtItem(0).Text) > Val(txtItem(1).Text) Then
            Call MsgBox("The min cannot exceed the max.", vbExclamation, "Warning...")
            Screen.MousePointer = vbDefault
            Exit Sub
        End If
        For i = 0 To lstSeason.ListCount - 1
            If UBound(season_id(i + 1).date_id) <= 0 Then
                Call MsgBox("No Date Ranges have been Entered for this Season " & i + 1 & ".", vbExclamation, "Warning...")
                lstSeason.ListIndex = i
                Screen.MousePointer = vbDefault
                Exit Sub
            End If
            If UBound(season_id(i + 1).comp_id) <= 0 Then
                Call MsgBox("No Pricing Components have been Entered for this Season " & i + 1 & ".", vbExclamation, "Warning...")
                lstSeason.ListIndex = i
                Screen.MousePointer = vbDefault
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
                                        Screen.MousePointer = vbDefault
                                        Call MsgBox("Date Range " & Format(season_id(i).date_id(j).begDate, gDateFmt) & " - " & Format(season_id(i).date_id(j).endDate, gDateFmt) & " in " & lstSeason.List(i) & vbCrLf & " Conflicts with the date range " & Format(season_id(k).date_id(l).begDate, gDateFmt) & " - " & Format(season_id(k).date_id(l).endDate, gDateFmt) & " in " & lstSeason.List(k - 1) & vbCrLf & "Please adjust one of the Date Ranges.", vbExclamation, "Warning")
                                        Exit Sub
                                    End If
                                End If
                            Next l
                        Else
                            For l = 1 To UBound(season_id(k).date_id)
                                If season_id(k).date_id(l).counter > 0 Then
                                    If (season_id(i).date_id(j).begDate >= season_id(k).date_id(l).begDate And season_id(i).date_id(j).begDate <= season_id(k).date_id(l).endDate) Or (season_id(i).date_id(j).endDate >= season_id(k).date_id(l).begDate And season_id(i).date_id(j).endDate <= season_id(k).date_id(l).endDate) Then
                                        Screen.MousePointer = vbDefault
                                        Call MsgBox("Date Range " & Format(season_id(i).date_id(j).begDate, gDateFmt) & " - " & Format(season_id(i).date_id(j).endDate, gDateFmt) & " in " & lstSeason.List(i - 1) & vbCrLf & " Conflicts with the date range " & Format(season_id(k).date_id(l).begDate, gDateFmt) & " - " & Format(season_id(k).date_id(l).endDate, gDateFmt) & " in " & lstSeason.List(k - 1) & vbCrLf & "Please adjust one of the Date Ranges.", vbExclamation, "Warning")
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
                Screen.MousePointer = vbDefault
                Exit Sub
            End If
        End If
        For i = 0 To lstSeason.ListCount - 1
            For j = 1 To UBound(season_id(i + 1).date_id)
                If season_id(i + 1).date_id(j).counter > 0 Then
                    For k = 1 To UBound(season_id(i + 1).comp_id)
                        If season_id(i + 1).comp_id(k).counter > 0 Then
                            For l = 0 To lstSup.ListCount - 1
                                txtSQL$ = "INSERT INTO contract_detail (contract_id, supplier_id, "
                                txtSQL$ = txtSQL$ & "guest_config_id, room_type_id, code1, "
                                txtSQL$ = txtSQL$ & "max_child_age, start_date, end_date, min_config, "
                                txtSQL$ = txtSQL$ & "max_config, price_desc, price_quantity, cost, tax, gst_net,"
                                txtSQL$ = txtSQL$ & "wkend_def, wkend_cost, wkend_tax, wkend_gst, consecutive, "
                                txtSQL$ = txtSQL$ & "free_code, pool_code, comments, comments2, season_no, "
                                txtSQL$ = txtSQL$ & "voucher, days_of_week, rate_type, required) VALUES "
                                txtSQL$ = txtSQL$ & "(" & Me.Tag
                                txtSQL$ = txtSQL$ & ", " & lstSup.ItemData(l)
                                txtSQL$ = txtSQL$ & ", " & cmbGuest.ItemData(cmbGuest.ListIndex)
                                txtSQL$ = txtSQL$ & ", " & cmbRoom.ItemData(cmbRoom.ListIndex)
                                txtSQL$ = txtSQL$ & ", " & cmbBoard.ItemData(cmbBoard.ListIndex)
                                txtSQL$ = txtSQL$ & ", " & txtItem(3).Text
                                txtSQL$ = txtSQL$ & ", '" & season_id(i + 1).date_id(j).begDate & "'"
                                txtSQL$ = txtSQL$ & ", '" & season_id(i + 1).date_id(j).endDate & "'"
                                txtSQL$ = txtSQL$ & ", " & txtItem(0).Text
                                txtSQL$ = txtSQL$ & ", " & txtItem(1).Text
                                txtSQL$ = txtSQL$ & ", " & season_id(i + 1).comp_id(k).price_desc
                                txtSQL$ = txtSQL$ & ", " & season_id(i + 1).comp_id(k).quantity
                                txtSQL$ = txtSQL$ & ", " & season_id(i + 1).comp_id(k).cost
                                txtSQL$ = txtSQL$ & ", " & season_id(i + 1).comp_id(k).tax
                                txtSQL$ = txtSQL$ & ", " & season_id(i + 1).comp_id(k).GST_net
                                txtSQL$ = txtSQL$ & ", '" & season_id(i + 1).comp_id(k).wkend_def & "'"
                                txtSQL$ = txtSQL$ & ", " & season_id(i + 1).comp_id(k).wkend_cost
                                txtSQL$ = txtSQL$ & ", " & season_id(i + 1).comp_id(k).wkend_tax
                                txtSQL$ = txtSQL$ & ", " & season_id(i + 1).comp_id(k).wkend_GST
                                txtSQL$ = txtSQL$ & ", " & season_id(i + 1).date_id(j).consecutive
                                If lbl(3).Tag = 1 Then
                                    txtSQL$ = txtSQL$ & "'" & season_id(i + 1).date_id(j).free & "'"
                                Else
                                    txtSQL$ = txtSQL$ & ", '" & season_id(i + 1).comp_id(k).duration & "'"
                                End If
                                txtSQL$ = txtSQL$ & " '" & season_id(i + 1).date_id(j).pool & "'"
                                txtSQL$ = txtSQL$ & ", '" & FixQuote(season_id(i + 1).date_id(j).comments) & "'"
                                txtSQL$ = txtSQL$ & ", '" & FixQuote(season_id(i + 1).date_id(j).comments2) & "', "
                                txtSQL$ = txtSQL$ & " & i + 1 "
                                txtSQL$ = txtSQL$ & ", " & season_id(i + 1).date_id(j).voucher
                                txtSQL$ = txtSQL$ & ", '" & season_id(i + 1).date_id(j).days_def & "'"
                                txtSQL$ = txtSQL$ & ", " & season_id(i + 1).comp_id(k).rate_type
                                If Right(lstSup.List(i), 5) = "(Req)" Then
                                    txtSQL$ = txtSQL$ & ", 0)"
                                Else
                                    txtSQL$ = txtSQL$ & ", 1)"
                                End If
                                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                                    gDB.RollbackTrans
                                    Screen.MousePointer = vbDefault
                                    Exit Sub
                                End If
                            Next l
                        End If
                    Next k
                End If
            Next j
        Next i
        If Nseason = 1 Then
            If MsgBox("Would you like to copy the new seasons into all the other Guest Configurations?", vbYesNo, "Copy") = vbYes Then
                txtSQL$ = "SELECT DISTINCT supplier_id, guest_config_id, room_type_id, code1, MAX(season_no) AS season, min_config, max_config FROM contract_detail WHERE contract_id = " & Me.Tag & " AND (guest_config_id <> 1 OR (guest_config_id = 1 AND supplier_id <> " & lstSup.ItemData(0) & ") OR (guest_config_id = 1 AND room_type_id <> " & cmbRoom.Tag & ") OR (guest_config_id = 1 AND code1 <> " & cmbBoard.Tag & ") OR (guest_config_id = 1 AND min_config <> " & Val(txtItem(0).Text) & ")) GROUP BY supplier_id, guest_config_id, room_type_id, code1, min_config, max_config"
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    Do Until RECSET(0).EOF
                        inSeason = RECSET(0)("season")
                        For i = 1 To lstSeason.ListCount
                            If season_id(i).new_season = 1 Then
                                inSeason = inSeason + 1
                                For j = 1 To UBound(season_id(i).date_id)
                                    txtSQL$ = "INSERT INTO contract_detail (contract_id, supplier_id, "
                                    txtSQL$ = txtSQL$ & "guest_config_id, room_type_id, code1, "
                                    txtSQL$ = txtSQL$ & "max_child_age, start_date, end_date, min_config, "
                                    txtSQL$ = txtSQL$ & "max_config, price_desc, price_quantity, cost, tax, gst_net,"
                                    txtSQL$ = txtSQL$ & "wkend_def, wkend_cost, wkend_tax, wkend_gst, consecutive, "
                                    txtSQL$ = txtSQL$ & "free_code, pool_code, comments, comments2, season_no, "
                                    txtSQL$ = txtSQL$ & "voucher, days_of_week, rate_type, required) VALUES ("
                                    txtSQL$ = txtSQL$ & Me.Tag & ", " & RECSET(0)("supplier_id") & ", " & RECSET(0)("guest_config_id") & ", " & RECSET(0)("room_type_id") & ", " & RECSET(0)("code1")
                                    txtSQL$ = txtSQL$ & ", " & txtItem(3).Text & ", '" & Format(season_id(i).date_id(j).begDate, gDateFmt) & "', '" & Format(season_id(i).date_id(j).endDate, gDateFmt) & "', " & RECSET(0)("min_config") & ", " & RECSET(0)("max_config") & ", 1, 1, 0, 0, 0, '-------', 0, 0, 0, " & season_id(i).date_id(j).consecutive & ", '', '"
                                    txtSQL$ = txtSQL$ & season_id(i).date_id(j).pool & "', '" & season_id(i).date_id(j).comments & "', '" & Trim(season_id(i).date_id(j).comments2) & "', " & inSeason & ", " & season_id(i).date_id(j).voucher & ", '" & season_id(i).date_id(j).days_def & "', 1, 0)"
                                    If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                                        gDB.RollbackTrans
                                        Exit Sub
                                    End If
                                Next j
                            End If
                        Next i
                        RECSET(0).MoveNext
                    Loop
                End If
            End If
        End If
        gDB.CommitTrans
        gCHANGE = True
        Call MsgBox("Your Data has been Successfully Saved.", vbExclamation, "Notice")
        Unload Me
        
    Case 1:     'Dash
    
    Case 2:     'Close
        Unload Me
    End Select
    Screen.MousePointer = vbDefault
    
End Sub

Private Sub Form_Activate()
Dim txtSQL$
Dim i, j, k, X, lastSeason, lastPrice, newComp As Integer
Dim rcds&
Dim lastBDate, lastEDate As Date

    If Loading Then
        Nseason = 0
        Select Case lbl(3).Tag
        Case 1, 10:     'Hotel
            txtSQL$ = "SELECT guest_config_id, description FROM supplier_guest_config_view ORDER BY guest_config_id"
            Call LoadBox(cmbGuest, txtSQL$, 0)
            
            If lbl(3).Tag = 1 Then
                txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'HOTEL CATEGORY' AND id > 0"
                Call LoadBox(cmbRoom, txtSQL$, 0)
            Else
                txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'CRUISE CATEGORY' AND id > 0"
                Call LoadBox_wText(cmbRoom, txtSQL$, 0, "[None]")
            End If
                
            txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'BOARD ARRANGEMENT ' AND id > 0"
            Call LoadBox(cmbBoard, txtSQL$, 0)
            
            lbl(4).Caption = "&Min/Max Nights:"
            
        Case 2:     'Transfer
            cmbGuest.AddItem "Per Item"
            cmbGuest.ItemData(cmbGuest.NewIndex) = 1
            cmbGuest.AddItem "Per Person", 1
            cmbGuest.ItemData(cmbGuest.NewIndex) = 2
            cmbGuest.ListIndex = 0
            cmbRoom.AddItem ""
            cmbRoom.ItemData(cmbRoom.NewIndex) = 0
            cmbRoom.ListIndex = 0
            
            txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'FIT PRICE CATEGORY' AND id > 0"
            Call LoadBox(cmbBoard, txtSQL$, 0)
            
            lbl(4).Caption = "&Min/Max Pax:"
            
        Case 3:     'Guide
            cmbGuest.AddItem "Per Item"
            cmbGuest.ItemData(cmbGuest.NewIndex) = 1
            cmbGuest.AddItem "Per Person", 1
            cmbGuest.ItemData(cmbGuest.NewIndex) = 2
            cmbGuest.ListIndex = 0
            
            txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'GUIDE CATEGORY' AND id > 0"
            Call LoadBox(cmbRoom, txtSQL$, 0)
            
            cmbBoard.AddItem ""
            cmbBoard.ItemData(cmbBoard.NewIndex) = 0
            cmbBoard.ListIndex = 0
            
            lbl(4).Caption = "&Min/Max Pax:"
            
        Case 4:     'Bus
            cmbGuest.AddItem "Per Item"
            cmbGuest.ItemData(cmbGuest.NewIndex) = 1
            cmbGuest.AddItem "Per Person", 1
            cmbGuest.ItemData(cmbGuest.NewIndex) = 2
            cmbGuest.ListIndex = 0
            
            txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'BUS CATEGORY' AND id > 0"
            Call LoadBox(cmbRoom, txtSQL$, 0)
            
            cmbBoard.AddItem ""
            cmbBoard.ItemData(cmbBoard.NewIndex) = 0
            cmbBoard.ListIndex = 0
           
            lbl(4).Caption = "&Min/Max Pax:"
            
        Case 5:     'Misc
            cmbGuest.AddItem "Per Item"
            cmbGuest.ItemData(cmbGuest.NewIndex) = 1
            cmbGuest.AddItem "Per Person", 1
            cmbGuest.ItemData(cmbGuest.NewIndex) = 2
            cmbGuest.ListIndex = 0
            
            txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'MISC CATEGORY' AND id > 0"
            Call LoadBox(cmbRoom, txtSQL$, 0)
            
            txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'FIT PRICE CATEGORY' AND id > 0"
            Call LoadBox(cmbBoard, txtSQL$, 0)
                     
            lbl(4).Caption = "&Min/Max Pax:"
            
        Case 8:     'FO / Land
            txtSQL$ = "SELECT guest_config_id, guest_desc FROM supplier_guest_config ORDER BY guest_config_id"
            Call LoadBox(cmbGuest, txtSQL$, 0)
            
            cmbRoom.AddItem ""
            cmbRoom.ItemData(cmbRoom.NewIndex) = 0
            cmbRoom.ListIndex = 0
            
            cmbBoard.AddItem ""
            cmbBoard.ItemData(cmbBoard.NewIndex) = 0
            cmbBoard.ListIndex = 0
            
            lbl(4).Caption = "&Min/Max Pax:"
            
        Case 11:    'Car Rental
            cmbGuest.AddItem "Per Item"
            cmbGuest.ItemData(cmbGuest.NewIndex) = 1
            cmbGuest.AddItem "Per Person", 1
            cmbGuest.ItemData(cmbGuest.NewIndex) = 2
            cmbGuest.ListIndex = 0
            txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'CAR CATEGORY' AND id > 0"
            Call LoadBox(cmbRoom, txtSQL$, 0)
            cmbRoom.ListIndex = 0
            
            cmbBoard.AddItem ""
            cmbBoard.ItemData(cmbBoard.NewIndex) = 0
            cmbBoard.ListIndex = 0
            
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
                    mnu(i).Enabled = False
                Next i
                For i = 0 To 2
                    datmnu(i).Enabled = False
                    commnu(i).Enabled = False
                Next i
                For i = 0 To 4
                    If i <> 2 Then
                        If i = 4 Then
                            supmnu(i).Enabled = False
                        Else
                            supmnu(i).Enabled = False
                            seamnu(i).Enabled = False
                        End If
                    End If
                Next
                cmbGuest.Enabled = False
                cmbRoom.Enabled = False
                cmbBoard.Enabled = False
                txtItem(0).Enabled = False
                txtItem(1).Enabled = False
                txtItem(3).Enabled = False
            Else
                For i = 1 To 4
                    mnu(i).Enabled = True
                Next i
                For i = 0 To 2
                    datmnu(i).Enabled = True
                    commnu(i).Enabled = True
                Next i
                For i = 0 To 4
                    If i <> 2 Then
                        If i = 4 Then
                            supmnu(i).Enabled = True
                        Else
                            supmnu(i).Enabled = True
                            seamnu(i).Enabled = True
                        End If
                    End If
                Next
                cmbGuest.Enabled = True
                cmbRoom.Enabled = True
                cmbBoard.Enabled = True
                txtItem(0).Enabled = True
                txtItem(1).Enabled = True
                txtItem(3).Enabled = True
            End If
            txtSQL$ = "SELECT * FROM contract_detail WHERE "
            txtSQL$ = txtSQL$ & " contract_id = " & Me.Tag & " AND supplier_id = " & lstSup.ItemData(0) & " AND guest_config_id = " & cmbGuest.Tag & " AND code1 = " & cmbBoard.Tag & " AND room_type_id = " & cmbRoom.Tag & " AND min_config = " & txtItem(0).Text & " AND max_config = " & txtItem(1).Text
            txtSQL$ = txtSQL$ & " ORDER BY season_no, start_date"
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
                        X = UBound(season_id) + 1
                        ReDim Preserve season_id(X)
                        ReDim season_id(X).comp_id(0)
                        ReDim season_id(X).date_id(0)
                        season_id(X).new_season = 0
                        lastPrice = 0
                        
                        i = UBound(season_id(X).date_id) + 1
                        ReDim Preserve season_id(X).date_id(i)
                        season_id(X).date_id(i).counter = i
                        season_id(X).date_id(i).begDate = Format(RECSET(0)("start_date"), gDateFmt)
                        season_id(X).date_id(i).endDate = Format(RECSET(0)("end_date"), gDateFmt)
                        season_id(X).date_id(i).consecutive = RECSET(0)("consecutive")
                        season_id(X).date_id(i).voucher = RECSET(0)("voucher")
                        season_id(X).date_id(i).days_def = RECSET(0)("days_of_week")
                        season_id(X).date_id(i).pool = "" & RECSET(0)("pool_code")
                        season_id(X).date_id(i).comments = "" & RECSET(0)("comments")
                        season_id(X).date_id(i).comments2 = "" & Trim(RECSET(0)("comments2"))
                        If lbl(3).Tag = 1 Then
                            season_id(X).date_id(i).free = "" & RECSET(0)("free_code")
                        Else
                            season_id(X).date_id(i).free = ""
                        End If
                        newComp = 1
                        
                    ElseIf Format(lastBDate, gDateFmt) <> Format(RECSET(0)("start_date"), gDateFmt) Or Format(lastEDate, gDateFmt) <> Format(RECSET(0)("end_date"), gDateFmt) Then
                        i = UBound(season_id(X).date_id) + 1
                        ReDim Preserve season_id(X).date_id(i)
                        season_id(X).date_id(i).counter = i
                        season_id(X).date_id(i).begDate = Format(RECSET(0)("start_date"), gDateFmt)
                        season_id(X).date_id(i).endDate = Format(RECSET(0)("end_date"), gDateFmt)
                        season_id(X).date_id(i).consecutive = RECSET(0)("consecutive")
                        season_id(X).date_id(i).voucher = RECSET(0)("voucher")
                        season_id(X).date_id(i).days_def = RECSET(0)("days_of_week")
                        season_id(X).date_id(i).pool = "" & RECSET(0)("pool_code")
                        season_id(X).date_id(i).comments = "" & RECSET(0)("comments")
                        season_id(X).date_id(i).comments2 = "" & Trim(RECSET(0)("comments2"))
                        If lbl(3).Tag = 1 Then
                            season_id(X).date_id(i).free = "" & RECSET(0)("free_code")
                        Else
                            season_id(X).date_id(i).free = ""
                        End If
                        newComp = 0
                    End If
                                                    
                    If newComp = 1 And lastPrice <> RECSET(0)("price_desc") Then
                        j = UBound(season_id(X).comp_id) + 1
                        ReDim Preserve season_id(X).comp_id(j)
                        season_id(X).comp_id(j).counter = j
                        season_id(X).comp_id(j).price_desc = RECSET(0)("price_desc")
                        season_id(X).comp_id(j).quantity = RECSET(0)("price_quantity")
                        season_id(X).comp_id(j).cost = RECSET(0)("cost")
                        season_id(X).comp_id(j).tax = RECSET(0)("tax")
                        season_id(X).comp_id(j).GST_net = RECSET(0)("GST_net")
                        season_id(X).comp_id(j).wkend_def = RECSET(0)("wkend_def")
                        season_id(X).comp_id(j).wkend_cost = RECSET(0)("wkend_cost")
                        season_id(X).comp_id(j).wkend_tax = RECSET(0)("wkend_tax")
                        season_id(X).comp_id(j).wkend_GST = RECSET(0)("wkend_GST")
                        season_id(X).comp_id(j).rate_type = RECSET(0)("rate_type")
                        If lbl(3).Tag <> 1 Then
                            season_id(X).comp_id(j).duration = "" & RECSET(0)("free_code")
                        Else
                            season_id(X).comp_id(j).duration = ""
                        End If
                    End If
                    
                    lastSeason = RECSET(0)("season_no")
                    lastPrice = RECSET(0)("price_desc")
                    lastBDate = RECSET(0)("start_date")
                    lastEDate = RECSET(0)("end_date")
                    RECSET(0).MoveNext
                Loop
            End If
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
    
    Call PositionForm(Me, Screen.ActiveForm, 500, 500)
    
    grdDate.Cols = 9
    clp1$ = "Start Date" & vbTab & "End Date" & vbTab & "Sell Days" & vbTab & "Consec" & vbTab & "Pool Code" & vbTab & "Comments" & vbTab & "Voucher" & vbTab & "Vch Comments" & vbTab & "Free"
    grdDate.ColWidth(0) = 0
    grdDate.ColWidth(1) = 1200
    grdDate.ColWidth(2) = 1200
    grdDate.ColWidth(3) = 1000
    grdDate.ColWidth(4) = 800
    grdDate.ColWidth(5) = 800
    grdDate.ColWidth(6) = 800
    grdDate.ColWidth(7) = 800
    grdDate.ColWidth(8) = 1200
    Call CLEARGrid(grdDate, clp1$)
    
    grdPrice.Cols = 10
    grdPrice.ColWidth(0) = 0
    grdPrice.ColWidth(1) = 1600
    clp2$ = "Component" & vbTab & "Quantity" & vbTab & "Rate" & vbTab & "Cost" & vbTab & "Tax" & vbTab & "GST" & vbTab & "Weekend" & vbTab & "W Cost" & vbTab & "W Tax" & vbTab & "W GST"
    
    
    flemnu(0).Enabled = False
    btnsel(0).Enabled = False

End Sub

Private Sub grdDate_DblClick()

    If lbl(0).Tag = "I" Or lbl(0).Tag = "S" Then Exit Sub
    If grdDate.TextArray(grdDate.Row * grdDate.Cols + 1) = "" Then
        datmnu_Click (0)
    Else
        datmnu_Click (2)
    End If
    
End Sub

Private Sub grdDate_MouseDown(Button As Integer, Shift As Integer, X As Single, y As Single)

    If Button = vbRightButton Then
        If grdDate.Row > 0 Then
            PopupMenu mnu(3)
        End If
    End If
    
End Sub


Private Sub grdPrice_DblClick()

    If lbl(0).Tag = "I" Or lbl(0).Tag = "S" Then Exit Sub
    If grdPrice.TextArray(grdPrice.Row * grdPrice.Cols + 1) = "" Then
        commnu_Click (0)
    Else
        commnu_Click (2)
    End If
    
End Sub

Private Sub grdPrice_MouseDown(Button As Integer, Shift As Integer, X As Single, y As Single)

    If Button = vbRightButton Then
        If grdPrice.Row > 0 Then
            PopupMenu mnu(4)
        End If
    End If
    
End Sub

Private Sub lstSeason_Click()
Dim i, j, k As Integer
Dim clp$
Dim txtSQL$

    If lbl(3).Tag = 10 Then
        clp$ = "Start Date" & vbTab & "End Date" & vbTab & "Sell Days" & vbTab & "Consec" & vbTab & "Markup" & vbTab & "Comm" & vbTab & "Voucher" & vbTab & "Pool Code"
    ElseIf lbl(3).Tag = 11 Then
        clp$ = "Start Date" & vbTab & "End Date" & vbTab & "Car Desc." & vbTab & "Sell Days" & vbTab & "Consec" & vbTab & "Markup" & vbTab & "Comm" & vbTab & "Voucher" & vbTab & "Pool Code"
    Else
        clp$ = "Start Date" & vbTab & "End Date" & vbTab & "Sell Days" & vbTab & "Consec" & vbTab & "Markup" & vbTab & "Comm" & vbTab & "Voucher" & vbTab & "Pool Code"
    End If
    Call CLEARGrid(grdDate, clp$)
    k = lstSeason.ListIndex + 1
    'load date grid
    If UBound(season_id(k).date_id) > 0 Then
        grdDate.Rows = grdDate.FixedRows + UBound(season_id(k).date_id) + 1
        i = 0
        j = 0
        Do Until i = UBound(season_id(k).date_id)
            i = i + 1
            If season_id(k).date_id(i).counter > 0 Then
                j = j + 1
                grdDate.Row = j
                grdDate.RowData(j) = season_id(k).date_id(i).counter
                grdDate.TextMatrix(j, 1) = Format(season_id(k).date_id(i).begDate, gDateFmt)
                grdDate.TextMatrix(j, 2) = Format(season_id(k).date_id(i).endDate, gDateFmt)
                grdDate.TextMatrix(j, 3) = season_id(k).date_id(i).days_def
                If season_id(k).date_id(i).consecutive = 1 Then
                    grdDate.TextMatrix(j, 4) = "Y"
                Else
                    grdDate.TextMatrix(j, 4) = "N"
                End If
                grdDate.TextMatrix(j, 5) = season_id(k).date_id(i).markup & "%"
                grdDate.TextMatrix(j, 6) = season_id(k).date_id(i).min_comm & "/" & season_id(k).date_id(i).max_comm
                If season_id(k).date_id(i).voucher = 1 Then
                    grdDate.TextMatrix(j, 7) = "Y"
                Else
                    grdDate.TextMatrix(j, 7) = "N"
                End If
                grdDate.TextMatrix(j, 8) = season_id(k).date_id(i).pool
            End If
        Loop
    End If
    
    'load price grid
    clp$ = "Component" & vbTab & "Quantity" & vbTab & "Cost" & vbTab & "Price" & vbTab & "Wknd Cost" & vbTab & "Wknd Price" & vbTab & "Non-Comm"
    Call CLEARGrid(grdPrice, clp$)
    k = lstSeason.ListIndex + 1
    If UBound(season_id(k).comp_id) > 0 Then
        grdPrice.Rows = grdPrice.FixedRows + UBound(season_id(k).comp_id) + 1
        i = 0
        j = 0
       
        Do Until i = UBound(season_id(k).comp_id)
            i = i + 1
            If season_id(k).comp_id(i).counter > 0 Then
                j = j + 1
                grdPrice.RowData(j) = season_id(k).comp_id(i).counter
                
                If lbl(3).Tag = 11 Then
                    If season_id(k).comp_id(i).price_desc = 1 Then
                        clp$ = "Per Item"
                    Else
                        clp$ = "Per Person"
                    End If
                ElseIf lbl(3).Tag = 5 Or lbl(3).Tag = 2 Then
                    If season_id(k).comp_id(i).price_desc = 1 Then
                        clp$ = "Per Item"
                    Else
                        clp$ = "Per Person"
                    End If
                ElseIf lbl(3).Tag = 3 Or lbl(3).Tag = 4 Then
                    txtSQL$ = "SELECT description FROM lookup WHERE type = 'BUS CATEGORY' AND id = " & season_id(k).comp_id(i).price_desc
                    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                        clp$ = RECSET(0)("description")
                    Else
                        clp$ = ""
                    End If
                Else
                    txtSQL$ = "SELECT description FROM lookup WHERE type = 'FIT PRICE CATEGORY' AND id = " & season_id(k).comp_id(i).price_desc
                    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                        clp$ = RECSET(0)("description")
                    Else
                        clp$ = ""
                    End If
                End If
                grdPrice.TextMatrix(j, 1) = clp$
                grdPrice.TextMatrix(j, 2) = season_id(k).comp_id(i).quantity
                grdPrice.TextMatrix(j, 3) = Format(season_id(k).comp_id(i).cost, "###0.00;-###0.00")
                grdPrice.TextMatrix(j, 4) = Format(season_id(k).comp_id(i).price, "###0.00;-###0.00")
                grdPrice.TextMatrix(j, 5) = Format(season_id(k).comp_id(i).wkend_cost, "###0.00;-###0.00")
                grdPrice.TextMatrix(j, 6) = Format(season_id(k).comp_id(i).wkend_price, "###0.00;-###0.00")
                grdPrice.TextMatrix(j, 7) = Format(season_id(k).comp_id(i).non_comm, "###0.00;-###0.00")
            End If
        Loop
    End If
    
End Sub

Private Sub lstSeason_MouseDown(Button As Integer, Shift As Integer, X As Single, y As Single)

    If Button = vbRightButton Then
        PopupMenu mnu(2)
    End If
    
End Sub



Private Sub lstSup_MouseDown(Button As Integer, Shift As Integer, X As Single, y As Single)

    If Button = vbRightButton Then
        PopupMenu mnu(1)
    End If
    
End Sub

Private Sub seamnu_Click(Index As Integer)
Dim txtSQL$
Dim i, X, lastSeason As Integer
Dim lastBDate, lastEDate
                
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
                'Only Set New Season Flag = True if the Guest configuration is a Twin
            End If
        End If
        
    Case 1:     'Remove Season
        If MsgBox("Are you sure you want to Remove " & lstSeason.List(lstSeason.ListIndex) & " ?", vbYesNo, "Confirm") = vbNo Then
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
        
        flemnu(0).Enabled = True
        btnsel(0).Enabled = True
    
    Case 2:     'Dash
    
    Case 3:     'Copy Seasons
        If lstSeason.ListCount > 0 Then
            If MsgBox("Copying Seasons will erase any existing data you have currently entered.  Are you sure you wish to continue?", vbYesNo, "Confirm") = vbNo Then Exit Sub
        End If
        
        Load frmAddConSea
        frmAddConSea.Tag = Me.Tag
        frmAddConSea.lbl(0).Tag = lbl(3).Tag
        frmAddConSea.Show vbModal
        
        If Val(lstSeason.Tag) = 1 Then
            txtSQL$ = "SELECT DISTINCT season_no, start_date, end_date, consecutive, markup, voucher, free_code, pool_code, min_comm, max_comm, comments, comments2, days_of_week, max_child_age, price_desc, price_quantity, cost, price, wkend_cost, wkend_price, wkend_def, non_commission, rate_type, extend_price FROM contract_detail WHERE "
            txtSQL$ = txtSQL$ & " contract_id = " & Me.Tag & " AND supplier_id = " & frmAddConSea.cmbSup.ItemData(frmAddConSea.cmbSup.ListIndex) & " AND guest_config_id = " & frmAddConSea.cmbGuest.ItemData(frmAddConSea.cmbGuest.ListIndex) & " AND room_type_id = " & frmAddConSea.cmb1.ItemData(frmAddConSea.cmb1.ListIndex) & " AND code1 = " & frmAddConSea.cmb2.ItemData(frmAddConSea.cmb2.ListIndex) & " AND min_config = " & frmAddConSea.cmbM.ItemData(frmAddConSea.cmbM.ListIndex) & " AND max_config = " & Trim(Right(frmAddConSea.cmbM.Text, Len(Trim(frmAddConSea.cmbM.Text)) - InStr(1, Trim(frmAddConSea.cmbM.Text), "-")))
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
                        X = UBound(season_id) + 1
                        ReDim Preserve season_id(X)
                        ReDim season_id(X).comp_id(0)
                        ReDim season_id(X).date_id(0)
                        season_id(X).new_season = 0
                    End If
                        
                    If Format(lastBDate, gDateFmt) <> Format(RECSET(0)("start_date"), gDateFmt) Or Format(lastEDate, gDateFmt) <> Format(RECSET(0)("end_date"), gDateFmt) Then
                        i = UBound(season_id(X).date_id) + 1
                        ReDim Preserve season_id(X).date_id(i)
                        season_id(X).date_id(i).counter = i
                        season_id(X).date_id(i).begDate = Format(RECSET(0)("start_date"), "m/d/yyyy")
                        season_id(X).date_id(i).endDate = Format(RECSET(0)("end_date"), "m/d/yyyy")
                        season_id(X).date_id(i).consecutive = RECSET(0)("consecutive")
                        season_id(X).date_id(i).markup = RECSET(0)("markup")
                        season_id(X).date_id(i).min_comm = RECSET(0)("min_comm")
                        season_id(X).date_id(i).max_comm = RECSET(0)("max_comm")
                        season_id(X).date_id(i).voucher = RECSET(0)("voucher")
                        season_id(X).date_id(i).days_def = RECSET(0)("days_of_week")
                        If Not IsNull(RECSET(0)("free_code")) Then
                            season_id(X).date_id(i).free = RECSET(0)("free_code")
                        Else
                            season_id(X).date_id(i).free = ""
                        End If
                        If Not IsNull(RECSET(0)("pool_code")) Then
                            season_id(X).date_id(i).pool = RECSET(0)("pool_code")
                        Else
                            season_id(X).date_id(i).pool = ""
                        End If
                        If Not IsNull(RECSET(0)("comments")) Then
                            season_id(X).date_id(i).comments = Trim(RECSET(0)("comments"))
                        Else
                            season_id(X).date_id(i).comments = ""
                        End If
                        If Not IsNull(RECSET(0)("comments2")) Then
                            season_id(X).date_id(i).comments2 = Trim(RECSET(0)("comments2"))
                        Else
                            season_id(X).date_id(i).comments2 = ""
                        End If
                    End If
                                
                    ReDim Preserve season_id(X).comp_id(0)
'                    season_id(X).comp_id(j).counter = j
'                    season_id(X).comp_id(j).cost = RECSET(0)("cost")
'                    season_id(X).comp_id(j).rate = RECSET(0)("extend_price")
'                    season_id(X).comp_id(j).price = RECSET(0)("price")
'                    season_id(X).comp_id(j).price_desc = RECSET(0)("price_desc")
'                    season_id(X).comp_id(j).Quantity = RECSET(0)("price_quantity")
'                    season_id(X).comp_id(j).wkend_def = RECSET(0)("wkend_def")
'                    season_id(X).comp_id(j).wkend_cost = RECSET(0)("wkend_cost")
'                    season_id(X).comp_id(j).wkend_price = RECSET(0)("wkend_price")
'                    season_id(X).comp_id(j).non_comm = RECSET(0)("non_commission")
'                    season_id(X).comp_id(j).rate_type = RECSET(0)("rate_type")
                                         
                    lastSeason = RECSET(0)("season_no")
                    lastBDate = RECSET(0)("start_date")
                    lastEDate = RECSET(0)("end_date")
                    RECSET(0).MoveNext
                Loop
            End If
            If lstSeason.ListCount > 0 Then
                lstSeason.ListIndex = 0
            End If
            Unload frmAddConSea
        End If
        
    End Select
    
End Sub

Private Sub supmnu_Click(Index As Integer)
Dim txtSQL$

    Select Case Index
    Case 0:     'Add Supplier
        gCHANGE = False
        Load frmFindRefSel
        frmFindRefSel.Tag = Me.Tag
        frmFindRefSel.optRef(0).Enabled = False
        frmFindRefSel.optRef(1).Value = True
        frmFindRefSel.Show vbModal
        If gCHANGE Then
            If frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.Row) > 0 Then
                frmFindRefSel.grdRef.Col = 1
                If InStr(frmFindRefSel.grdRef.Text, ",") > 0 Then
                    lstSup.AddItem Left(frmFindRefSel.grdRef.Text, InStr(frmFindRefSel.grdRef.Text, ",") - 1)
                    lstSup.ItemData(lstSup.NewIndex) = frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.Row)
                Else
                    lstSup.AddItem frmFindRefSel.grdRef.Text
                    lstSup.ItemData(lstSup.NewIndex) = frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.Row)
                End If
                flemnu(0).Enabled = True
                btnsel(0).Enabled = True
            End If
            Unload frmFindRefSel
            txtSQL$ = "SELECT contract.city_id as con_city, supplier.city_id AS sup_city FROM contract, supplier WHERE contract_id = " & Me.Tag & " AND supplier_id = " & lstSup.ItemData(lstSup.NewIndex)
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                If RECSET(0)("con_city") <> RECSET(0)("sup_city") Then
                    Call MsgBox("Supplier's city does not match the city for the contract.", vbExclamation, "Warning")
                End If
            End If
        End If
            
    Case 1:     'Delete Supplier
        If lstSup.ListIndex < 0 Then Exit Sub
                
        lstSup.RemoveItem lstSup.ListIndex
        
        flemnu(0).Enabled = True
        btnsel(0).Enabled = True
    
    Case 2:     'Dash
    
    Case 3:     'Required
        If Right(lstSup.List(lstSup.ListIndex), 5) <> "(Req)" Then
            lstSup.List(lstSup.ListIndex) = lstSup.List(lstSup.ListIndex) & " (Req)"
        End If
        
    Case 4:     'UnTag
        If Right(lstSup.List(lstSup.ListIndex), 5) = "(Req)" Then
            lstSup.List(lstSup.ListIndex) = Left(lstSup.List(lstSup.ListIndex), Len(lstSup.List(lstSup.ListIndex)) - 5)
        End If
        
    End Select
    
End Sub

Private Sub txtitem_Change(Index As Integer)

    If Loading Then Exit Sub
    
    flemnu(0).Enabled = True
    btnsel(0).Enabled = True
        
End Sub

Private Sub txtItem_LostFocus(Index As Integer)

    If Loading Then Exit Sub
    
    If Len(Trim(txtItem(3).Text)) < 1 Then
        If Not IsNumeric(Trim(txtItem(3).Text)) Then
            Call MsgBox("Enter Numeric Values Only.", vbExclamation, "Please")
            txtItem(3).SetFocus
            Exit Sub
        End If
    End If
    
End Sub

