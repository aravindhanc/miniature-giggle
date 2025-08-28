VERSION 5.00
Begin VB.Form frmRescoLog 
   Caption         =   "Resco Log for Reservation# "
   ClientHeight    =   7005
   ClientLeft      =   1320
   ClientTop       =   1845
   ClientWidth     =   11865
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7005
   ScaleWidth      =   11865
   Begin VB.TextBox txtLog 
      Height          =   6255
      Left            =   120
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   1
      Top             =   120
      Width           =   11535
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "Exit"
      Height          =   375
      Left            =   10560
      TabIndex        =   0
      Top             =   6480
      Width           =   1095
   End
End
Attribute VB_Name = "frmRescoLog"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdExit_Click()
    Unload Me
End Sub

Private Sub Form_Activate()
Dim txtSQL As String

    Me.Caption = Me.Caption & Me.Tag
    txtLog = ""

    txtSQL = "SELECT convert(varchar(20), history_date, 113) as history_date, comments FROM dbo.fit_trip_history (nolock) WHERE trip_id = " & Me.Tag & " AND history_action = 'RESCO' ORDER BY trip_id, seq_no"
    If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
        Do Until RECSET(0).EOF
            txtLog = txtLog & RECSET(0)("history_date") & vbTab & Trim(RECSET(0)("comments")) & vbCrLf
            RECSET(0).MoveNext
        Loop
    End If
End Sub
