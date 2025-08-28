VERSION 5.00
Begin VB.Form frmAddWeb 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "'"
   ClientHeight    =   10050
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9255
   Icon            =   "frmAddWeb.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   10050
   ScaleWidth      =   9255
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   4560
      TabIndex        =   7
      Top             =   9480
      Width           =   1215
   End
   Begin VB.CommandButton btnSave 
      Caption         =   "&Save"
      Height          =   375
      Left            =   3240
      TabIndex        =   6
      Top             =   9480
      Width           =   1215
   End
   Begin VB.TextBox txtItem 
      Height          =   4215
      Index           =   1
      Left            =   120
      MaxLength       =   5800
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   1
      Top             =   5040
      Width           =   9015
   End
   Begin VB.TextBox txtItem 
      Height          =   4215
      Index           =   0
      Left            =   120
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   0
      Top             =   360
      Width           =   9015
   End
   Begin VB.Label lblCharCount 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "5800 character(s) remaining."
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
      Index           =   1
      Left            =   4920
      TabIndex        =   5
      Top             =   9480
      Width           =   4215
   End
   Begin VB.Label lblCharCount 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "2500 character(s) remaining."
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
      Left            =   4920
      TabIndex        =   4
      Top             =   105
      Visible         =   0   'False
      Width           =   4095
   End
   Begin VB.Label lbl 
      Caption         =   "Tour Notes: (Be sure to include any HTML Tags in the text below)"
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   3
      Top             =   4800
      Width           =   5535
   End
   Begin VB.Label lbl 
      Caption         =   "Web Remarks: (Be sure to include any HTML Tags in the text below)"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   5535
   End
End
Attribute VB_Name = "frmAddWeb"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' dc-mod #1369 2013-05-30 Increase screen size & add additional textbox for "Tour Notes".
' dc-mod #1613 2013-07-04 Restrict tour notes input to 2500 chars.
' dc-mod #1613 2013-07-04 Add char counter to display remaining chars.

Option Explicit

Dim Loading As Boolean

Private Sub btnCancel_Click()

    Unload Me
    
End Sub

Private Sub btnSave_Click()
Dim txtSQL$

    ' dc-mod #1369
    txtSQL$ = "UPDATE package_header SET web_remarks = '" & Trim(txtItem(0).Text) & "', tour_notes = '" & Trim(txtItem(1).Text) & "' WHERE package_id = " & Me.Tag
    If ATTEMPT(0, TRANSACTION, txtSQL$, False) > 0 Then
        Call MsgBox("Your data has been successfully Saved.", vbExclamation, GetAppTitle)
    End If
    Unload Me
    ' end
    
End Sub

Private Sub Form_Activate()
Dim txtSQL$
    
    ' dc-mod #1369
    txtItem(0).Text = ""
    txtItem(1).Text = ""
    txtSQL$ = "SELECT web_remarks, tour_notes FROM package_header WHERE package_id = " & Me.Tag
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        If vb6IsNull(RECSET(0)("web_remarks")) Then
            txtItem(0).Text = ""
        Else
            txtItem(0).Text = RECSET(0)("web_remarks")
            Call txtItem_KeyUp(0, 0, 0)
        End If
        If vb6IsNull(RECSET(0)("tour_notes")) Then
            txtItem(1).Text = ""
        Else
            txtItem(1).Text = RECSET(0)("tour_notes")
            Call txtItem_KeyUp(1, 0, 0)
        End If
    End If
    ' end
    
End Sub

Private Sub Form_Load()
    Loading = True
End Sub

' dc-mod #1613
Private Sub txtItem_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
     lblCharCount(Index).Caption = (txtItem(Index).MaxLength - Len(txtItem(Index).Text)) & " character(s) remaining."
End Sub
' end
