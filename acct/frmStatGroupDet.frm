VERSION 5.00
Begin VB.Form frmStatGroupDet 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Statement Group Detail"
   ClientHeight    =   3285
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3360
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3285
   ScaleWidth      =   3360
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   0
      ScaleHeight     =   615
      ScaleWidth      =   3360
      TabIndex        =   8
      Top             =   2670
      Width           =   3360
      Begin VB.CommandButton cmd 
         Caption         =   "&Save"
         Height          =   375
         Index           =   0
         Left            =   960
         TabIndex        =   10
         Top             =   120
         Width           =   1095
      End
      Begin VB.CommandButton cmd 
         Caption         =   "&Cancel"
         Height          =   375
         Index           =   1
         Left            =   2160
         TabIndex        =   9
         Top             =   120
         Width           =   1095
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Account Range"
      Height          =   1575
      Left            =   240
      TabIndex        =   3
      Top             =   120
      Width           =   2775
      Begin VB.TextBox txtMask 
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   5
         Top             =   480
         Width           =   2000
      End
      Begin VB.TextBox txtMask 
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   4
         Top             =   1080
         Width           =   2000
      End
      Begin VB.Label lblMask 
         Caption         =   "Fro&m:"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   7
         Top             =   240
         Width           =   1575
      End
      Begin VB.Label lblMask 
         Caption         =   "T&o:"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   6
         Top             =   840
         Width           =   1575
      End
   End
   Begin VB.TextBox txtCons 
      Height          =   255
      Left            =   120
      TabIndex        =   2
      Top             =   2280
      Width           =   3135
   End
   Begin VB.CheckBox chkCons 
      Caption         =   "Consolidate Accounts into Single Total"
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   1800
      Width           =   3135
   End
   Begin VB.Label lblMask 
      Caption         =   "Total &Description:"
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   1
      Top             =   2040
      Width           =   2415
   End
End
Attribute VB_Name = "frmStatGroupDet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub chkCons_Click()

    If chkCons.Value = 1 Then
        txtCons.enabled = True
        lblMask(1).enabled = True
    Else
        txtCons.Text = ""
        txtCons.enabled = False
        lblMask(1).enabled = False
    End If
    
End Sub

Private Sub cmd_Click(Index As Integer)
    Dim txtSQL$
    Select Case Index
    Case 0: 'save
        gCHANGE = False
        If Not gMODIFY Then     'for add
            txtSQL$ = "INSERT INTO statement_group_detail(statement_id,group_id,begin_acct_mask,end_acct_mask,consolidation,cons_description) VALUES (" & txtMask(0).Tag & "," & Me.Tag & ",'" & Trim$(txtMask(0).Text) & "','" & Trim$(txtMask(1).Text) & "', '" & chkCons.Value & " ', '" & Trim$(txtCons.Text) & "' )"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                Exit Sub
            Else
                gCHANGE = True
                Unload Me
            End If
        Else        'for modify (gmodify=true)
            txtSQL$ = "UPDATE statement_group_detail SET begin_acct_mask='" & FixQuote(Trim$(txtMask(0).Text)) & "',"
            txtSQL$ = txtSQL$ & "end_acct_mask='" & FixQuote(Trim$(txtMask(1).Text)) & "',"
            txtSQL$ = txtSQL$ & "consolidation=" & chkCons.Value & ","
            txtSQL$ = txtSQL$ & "cons_description='" & txtCons.Text & "' "
            txtSQL$ = txtSQL$ & "WHERE statement_id = " & txtMask(0).Tag & " "
            txtSQL$ = txtSQL$ & "AND group_id = " & Me.Tag & ""
            txtSQL$ = txtSQL$ & " AND begin_acct_mask='" & txtMask(1).Tag & "'"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                Exit Sub
            Else
                gCHANGE = True
                Unload Me
            End If
        End If
                
    Case 1: 'cancel
        Unload Me
    End Select
    
End Sub

Private Sub Form_Activate()
Dim txtSQL$

    If gMODIFY Then
        txtSQL$ = "SELECT begin_acct_mask, end_acct_mask, consolidation, cons_description "
        txtSQL$ = txtSQL$ & "FROM statement_group_detail "
        txtSQL$ = txtSQL$ & "WHERE statement_id = " & txtMask(0).Tag & " "
        txtSQL$ = txtSQL$ & "AND group_id = " & Me.Tag & ""
        txtSQL$ = txtSQL$ & " AND begin_acct_mask='" & txtMask(1).Tag & "'"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            txtMask(0).Text = Format(RECSET(0)("begin_acct_mask"))
            txtMask(1).Text = Format(RECSET(0)("end_acct_mask"))
            chkCons.Value = RECSET(0)("consolidation")
            If RECSET(0)("consolidation") = 1 Then
                txtCons.Text = Format(RECSET(0)("cons_description"))
            End If
        End If
    Else
        txtMask(0).Text = ""
        txtMask(1).Text = ""
        txtCons.enabled = False
        chkCons.Value = 0
    End If
    
End Sub
