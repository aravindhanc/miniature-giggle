VERSION 5.00
Begin VB.Form frmSetOfficeDept 
   Caption         =   "Choose Office and Department"
   ClientHeight    =   3765
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5565
   Icon            =   "frmSetOfficeDept.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   3765
   ScaleWidth      =   5565
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3840
      TabIndex        =   2
      Top             =   3240
      Width           =   1335
   End
   Begin VB.CommandButton cmdApply 
      Caption         =   "Apply"
      Height          =   375
      Left            =   360
      TabIndex        =   1
      Top             =   3240
      Width           =   1335
   End
   Begin VB.ListBox lstODep 
      ForeColor       =   &H00800000&
      Height          =   2985
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   5295
   End
End
Attribute VB_Name = "frmSetOfficeDept"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdApply_Click()
    With Me.lstODep
        If .ListIndex > -1 Then
            gUser_department_ID = .ItemData(.ListIndex)
            Unload Me
        Else
            MsgBox "You must select an Office/Department.", vbCritical, GetAppTitle
        End If
    End With
End Sub
Private Sub cmdCancel_Click()
    Unload Me
End Sub
Private Sub Form_Load()
    LoadListBox
End Sub
Private Sub LoadListBox()

    Dim rs          As ADODB.Recordset
    Dim x           As String
    Dim i           As Integer
    Dim m           As Integer
    Dim osp         As VB6MousePointer
    
    On Error GoTo LLB_ERR
    
    osp = GetMousePointer
    Me.lstODep.clear
    SetMousePointer vb6hourglass
    
    x = "select * from vw_UserDepartments2" & _
        " where usr_uid=" & secLogonUsrUID & _
        " order by officeDept"
    
    Set rs = New ADODB.Recordset
    rs.Open x, gDB, adOpenForwardOnly, adLockReadOnly
    i = 0
    m = -1
    With rs
        Do Until .EOF
            Me.lstODep.AddItem ![officeDept]
            Me.lstODep.ItemData(i) = ![department_id]
            If ![department_id] = gUser_department_ID Then m = i
            i = i + 1
            .MoveNext
        Loop
    End With
    If m > -1 Then Me.lstODep.ListIndex = m
    
LLB_END:
    On Error Resume Next
    SetMousePointer osp
    Set rs = Nothing
    Exit Sub
LLB_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LLB_END
End Sub
