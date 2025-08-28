VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmInvGroup 
   Caption         =   "Form1"
   ClientHeight    =   3510
   ClientLeft      =   75
   ClientTop       =   405
   ClientWidth     =   7245
   LinkTopic       =   "Form1"
   ScaleHeight     =   3510
   ScaleWidth      =   7245
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnSel 
      Caption         =   "Close"
      Height          =   375
      Index           =   1
      Left            =   6000
      TabIndex        =   3
      Top             =   3120
      Width           =   1095
   End
   Begin VB.CommandButton btnSel 
      Caption         =   "Save"
      Height          =   375
      Index           =   0
      Left            =   4800
      TabIndex        =   2
      Top             =   3120
      Width           =   1095
   End
   Begin VB.TextBox txtItem 
      Height          =   285
      Left            =   120
      TabIndex        =   1
      Text            =   "Text1"
      Top             =   3120
      Visible         =   0   'False
      Width           =   1455
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid grdGroup 
      Height          =   2895
      Left            =   0
      TabIndex        =   0
      Top             =   120
      Width           =   7215
      _ExtentX        =   12726
      _ExtentY        =   5106
      _Version        =   393216
      Cols            =   5
      FixedCols       =   3
      AllowUserResizing=   1
      _NumberOfBands  =   1
      _Band(0).Cols   =   5
   End
End
Attribute VB_Name = "frmInvGroup"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Activate()

    
    txtSQL$ = Me.Tag
    clp$ = "Date" & vbTab & "Tour" & vbTab & "Group" & vbTab & "Group Allotment" & vbTab & "Confirmed allotment"
    Call LoadHGrid(grdGroup, txtSQL$, clp$)
    
End Sub

Private Sub Form_Load()

    grdGroup.Cols = 3
    grdGroup.ColWidth(0) = 0
    grdGroup.ColWidth(1) = 1000
    grdGroup.ColWidth(2) = 3000
    grdGroup.ColWidth(3) = 1200
    grdGroup.ColWidth(4) = 800
    grdGroup.ColWidth(5) = 800
    
End Sub


Private Sub grdGroup_EnterCell()

    If loading Then Exit Sub
    
    If grdGroup.Col > 3 And grdGroup.Row > 0 And grdGroup.Col <> 10 And grdGroup.Col <> 19 And grdGroup.Col <> 20 Then
        txtItem.Visible = True
        txtItem.Move grdGroup.Left + grdGroup.CellLeft, grdGroup.Top + grdGroup.CellTop, grdGroup.CellWidth, grdGroup.CellHeight
        txtItem.Text = grdGroup.Text
        txtItem.SetFocus
        txtItem.ZOrder 0
    Else
        txtItem.ZOrder 1
    End If
    
End Sub
Private Sub txtitem_Change()
Dim i As Integer

    If loading Then Exit Sub
    
    grdGroup.Redraw = False
    
    If grdGroup.Col = 4 Or grdGroup.Col = 5 Then
        For i = grdGroup.Row To grdGroup.RowSel
            grdGroup.TextMatrix(i, (grdGroup.Col)) = txtItem.Text   'kc
        Next i
    End If
    grdGroup.Redraw = True
    
End Sub


