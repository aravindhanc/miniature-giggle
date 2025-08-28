VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmCloseRes 
   Caption         =   "Open/Close"
   ClientHeight    =   2070
   ClientLeft      =   2955
   ClientTop       =   2190
   ClientWidth     =   5595
   LinkTopic       =   "Form1"
   ScaleHeight     =   2070
   ScaleWidth      =   5595
   Begin VB.Frame Frame1 
      Height          =   615
      Left            =   240
      TabIndex        =   4
      Top             =   120
      Width           =   5175
      Begin VB.Label lbl 
         Caption         =   "Current reservations cutoff date :"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   6
         Top             =   240
         Width           =   3135
      End
      Begin VB.Label lbl 
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   0
         Left            =   3360
         TabIndex        =   5
         Top             =   240
         Width           =   1695
      End
   End
   Begin VB.CommandButton cmd 
      Caption         =   "Update"
      Height          =   375
      Index           =   1
      Left            =   600
      TabIndex        =   1
      Top             =   1560
      Width           =   1215
   End
   Begin VB.CommandButton cmd 
      Caption         =   "Cancel"
      Height          =   375
      Index           =   0
      Left            =   3840
      TabIndex        =   2
      Top             =   1560
      Width           =   1215
   End
   Begin MSComCtl2.DTPicker dtPick 
      Height          =   315
      Left            =   3960
      TabIndex        =   0
      Top             =   1080
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   556
      _Version        =   393216
      CustomFormat    =   "d MMM yyyy"
      Format          =   65929219
      CurrentDate     =   36942
   End
   Begin VB.Label lbl 
      Caption         =   "Select Date to Open/Close :"
      Height          =   255
      Index           =   3
      Left            =   240
      TabIndex        =   3
      Top             =   1080
      Width           =   3615
   End
End
Attribute VB_Name = "frmCloseRes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmd_Click(Index As Integer)
    Dim txtSQL$
    If Index = 0 Then
        Unload Me
    Else
        If MsgBox("Are you sure you want to Close/Open this Reservation Cutoff Date", vbYesNo + vbQuestion, GetAppTitle) = vbYes Then
            txtSQL$ = "SELECT type FROM lookup WHERE id = " & gCoID & " AND type = 'RES CUTOFF'"
            If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
                txtSQL$ = "UPDATE lookup SET description = '" & Format(dtPick, gDateFmt) & "'"
                txtSQL$ = txtSQL$ & " WHERE type = 'RES CUTOFF' AND id = " & gCoID
            Else
                txtSQL$ = "INSERT INTO lookup (type, id, description) VALUES"
                txtSQL$ = txtSQL$ & " ('RES CUTOFF', " & gCoID & ")"
            End If
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then Exit Sub
            txtSQL$ = "SELECT description FROM lookup WHERE type = 'RES CUTOFF' AND id = " & gCoID
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                lbl(0).Caption = Format(Trim$(RECSET(0)("description")), gDateFmt)
            Else
                lbl(0).Caption = Now
            End If
        End If
    End If
End Sub
Private Sub Form_Load()
    Dim txtSQL$
    'Display current RES CUTOFF Date
    txtSQL$ = "SELECT description FROM lookup WHERE type = 'RES CUTOFF' AND id = " & gCoID
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        lbl(0).Caption = Format(Trim(RECSET(0)("description")), gDateFmt)
        dtPick.Value = Format(Trim(RECSET(0)("description")), gDateFmt)
    Else
        lbl(0).Caption = Now
        dtPick.Value = Now
    End If
End Sub
