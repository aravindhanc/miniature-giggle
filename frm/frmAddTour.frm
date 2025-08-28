VERSION 5.00
Begin VB.Form frmAddTour 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Select Package"
   ClientHeight    =   2295
   ClientLeft      =   150
   ClientTop       =   720
   ClientWidth     =   5895
   Icon            =   "frmAddTour.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2295
   ScaleWidth      =   5895
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox cmbPckg 
      Height          =   315
      Left            =   1800
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   1200
      Width           =   3855
   End
   Begin VB.CommandButton btnAdm 
      Caption         =   "&Cancel"
      Height          =   375
      Index           =   4
      Left            =   3360
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   1680
      Width           =   1215
   End
   Begin VB.CommandButton btnAdm 
      Caption         =   "Sa&ve"
      Height          =   375
      Index           =   2
      Left            =   1800
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   1680
      Width           =   1215
   End
   Begin VB.CommandButton btnAdm 
      Caption         =   "&Search"
      Height          =   375
      Index           =   0
      Left            =   4440
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   360
      Width           =   1215
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   1380
      TabIndex        =   1
      Top             =   360
      Width           =   2745
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Available  &Packages:"
      Height          =   255
      Index           =   4
      Left            =   120
      TabIndex        =   3
      Top             =   1200
      Width           =   1575
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   120
      X2              =   5760
      Y1              =   975
      Y2              =   975
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   120
      X2              =   5760
      Y1              =   960
      Y2              =   960
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   0
      X2              =   6360
      Y1              =   12
      Y2              =   12
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   6360
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Name:"
      Height          =   255
      Index           =   1
      Left            =   480
      TabIndex        =   0
      Top             =   360
      Width           =   735
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "S&earch"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Save"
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
Attribute VB_Name = "frmAddTour"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Integer

Const vNone As String = "[None]"

Private Sub btnAdm_Click(Index As Integer)

    Call flemnu_Click(Index)
    
End Sub

Private Sub cmbSup_Click()
Dim txtSQL$

    'If cmbSup.Text <> vNone Then
        'txtSQL$ = "SELECT DISTINCT 0, pool_code FROM package_detail_supplier WHERE package_id = " & cmbPckg.ItemData(cmbPckg.ListIndex) & " AND contract_id = " & cmbCnct.ItemData(cmbCnct.ListIndex) & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex) & " ORDER BY pool_code"
        'Call LoadBox_wText(cmbAllot, txtSQL$, 0, "[None]")
    'End If
    
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$

    Select Case Index
    Case 0:     'Search
        cmbPckg.clear
                
        txtItem.Text = Trim$(txtItem.Text)
        If Len(txtItem.Text) < 1 Then Exit Sub
               
        txtSQL$ = "SELECT package_id, pckg_description FROM package_header WHERE pckg_description LIKE '%" & FixQuote(txtItem.Text) & "%'"
        Call LoadBox(cmbPckg, txtSQL$, 0)
        
        cmbPckg.AddItem vNone
        cmbPckg.ItemData(cmbPckg.NewIndex) = 0
        cmbPckg.ListIndex = 0
            
    Case 2:     'Save
        gCHANGE = True
        frmTour.lbl(1).Tag = cmbPckg.ItemData(cmbPckg.ListIndex)
        Me.Hide
    Case 4:     'Cancel
        gCHANGE = False
        Unload Me
    End Select
    
End Sub
Private Sub txtItem_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        btnAdm_Click (0)
    End If
    
End Sub
