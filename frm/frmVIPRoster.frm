VERSION 5.00
Begin VB.Form frmVIPRoster 
   Caption         =   "Daily VIP Roster"
   ClientHeight    =   4515
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5550
   Icon            =   "frmVIPRoster.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   4515
   ScaleWidth      =   5550
   StartUpPosition =   3  'Windows Default
   Begin VB.ListBox lstOffice 
      ForeColor       =   &H00800000&
      Height          =   3765
      Left            =   120
      TabIndex        =   3
      Top             =   480
      Width           =   3615
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   4080
      TabIndex        =   2
      Top             =   1080
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Height          =   375
      Left            =   4080
      TabIndex        =   1
      Top             =   480
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "Office"
      Height          =   255
      Index           =   3
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1455
   End
End
Attribute VB_Name = "frmVIPRoster"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub cmdCancel_Click()
    Unload Me
End Sub
Private Sub cmdOk_Click()
    Dim f   As frmDailyPaxMovements
    Dim i   As Integer
    i = Me.lstOffice.ListIndex
    If i > -1 Then
        gTempLong = Me.lstOffice.ItemData(i)
        Set f = New frmDailyPaxMovements
        Load f
        frmDailyPaxMovements.Show
        Unload Me
    End If
End Sub
Private Sub Form_Load()
    LoadOffices
End Sub
Private Sub LoadOffices()

    Dim txtSQL          As String
    Dim i               As Integer
    Dim b               As Boolean
    
    txtSQL = "select office_id,rtrim(ltrim(office_name)) as office_name " & _
        "from office order by office_name"
    Me.lstOffice.clear
    Call LoadBox(lstOffice, txtSQL, -1)
    b = False
    i = 0
    With Me.lstOffice
       Do Until b Or i > .ListCount - 1
            If .ItemData(i) = gUser_office_ID Then
                b = True
                .ListIndex = i
            Else
                i = i + 1
            End If
        Loop
    End With
End Sub
Private Sub lstOffice_DblClick()
    If Me.lstOffice.ListIndex > -1 Then cmdOk_Click
End Sub
