VERSION 5.00
Begin VB.Form frmAddSubPckg 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Add Sub Package"
   ClientHeight    =   3975
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6330
   Icon            =   "frmAddSubPckg.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3975
   ScaleWidth      =   6330
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmd 
      Caption         =   "&Find"
      Height          =   255
      Index           =   0
      Left            =   5280
      TabIndex        =   7
      Top             =   480
      Width           =   855
   End
   Begin VB.PictureBox Picture1 
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   0
      ScaleHeight     =   615
      ScaleWidth      =   6255
      TabIndex        =   4
      Top             =   3360
      Width           =   6255
      Begin VB.CommandButton cmd 
         Caption         =   "&Cancel"
         Height          =   375
         Index           =   2
         Left            =   3960
         TabIndex        =   6
         Top             =   120
         Width           =   1095
      End
      Begin VB.CommandButton cmd 
         Caption         =   "&Save"
         Height          =   375
         Index           =   1
         Left            =   1200
         TabIndex        =   5
         Top             =   120
         Width           =   1095
      End
   End
   Begin VB.ListBox lstPckg 
      Height          =   2010
      Left            =   240
      TabIndex        =   1
      Top             =   1200
      Width           =   5895
   End
   Begin VB.TextBox txtPckg 
      Height          =   285
      Left            =   240
      TabIndex        =   0
      Top             =   480
      Width           =   4935
   End
   Begin VB.Label lbl 
      Caption         =   "List of Sub Packages:"
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   3
      Top             =   960
      Width           =   1695
   End
   Begin VB.Label lbl 
      Caption         =   "Enter a Package # or Description:"
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   2
      Top             =   240
      Width           =   2535
   End
End
Attribute VB_Name = "frmAddSubPckg"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmd_Click(Index As Integer)
Dim txtSQL$

    Select Case Index
    Case 0:
        If Len(Trim$(txtPckg.Text)) <= 0 Then
            Call MsgBox("Please Enter A Value.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        If IsNumeric(Trim$(txtPckg.Text)) Then
            txtSQL$ = "SELECT DISTINCT package_id, convert(varchar(10), package_id) + ' - ' + pckg_description FROM package_header WHERE package_id = " & Trim$(txtPckg.Text) & " AND pckg_type = 1 ORDER BY package_id"
        Else
            txtSQL$ = "SELECT DISTINCT package_id, convert(varchar(10), package_id) + ' - ' + pckg_description FROM package_header WHERE pckg_description like '%" & Trim$(FixQuote(txtPckg.Text)) & "%' AND pckg_type = 1 ORDER BY package_id"
        End If
        Call LoadBox(lstPckg, txtSQL$, 0)
        If lstPckg.ListCount > 0 Then
            cmd(1).enabled = True
        End If
        
    Case 1:
        If lstPckg.ListIndex < 0 Then
            Call MsgBox("Please Select a Package.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        gCHANGEITEM = True
        Me.Hide
    
    Case 2:
        Unload Me
    
    End Select
    
End Sub

Private Sub Form_Load()

    lstPckg.clear
    cmd(0).enabled = False
    cmd(1).enabled = False
    
End Sub

Private Sub lstPckg_DblClick()

    Call cmd_Click(1)
    
End Sub

Private Sub txtPckg_Change()
    
    cmd(0).enabled = True
    
End Sub

Private Sub txtPckg_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        Call cmd_Click(0)
    End If
    
End Sub
