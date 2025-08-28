VERSION 5.00
Begin VB.Form frmMenuDefPopUp 
   Caption         =   "Menu Definitions"
   ClientHeight    =   2985
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   2445
   LinkTopic       =   "Form1"
   ScaleHeight     =   2985
   ScaleWidth      =   2445
   StartUpPosition =   3  'Windows Default
   Begin VB.ListBox lstMenu 
      Height          =   2985
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   2415
   End
End
Attribute VB_Name = "frmMenuDefPopUp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    LoadMenuList
End Sub
Private Sub Form_Resize()
    With Me.lstMenu
        .Top = Me.ScaleTop
        .height = Me.ScaleHeight
        .Left = Me.ScaleLeft
        .width = Me.ScaleWidth
    End With
End Sub
Private Sub Form_Unload(Cancel As Integer)
    Dim i   As Long
    i = GetIdxPart(Me.lstMenu)
    gSelected_MenuDef = i
End Sub
Private Sub lstMenu_Click()
    Dim i   As Long
    i = GetIdxPart(Me.lstMenu)
    gSelected_MenuDef = i
End Sub
Private Sub lstMenu_DblClick()
    Unload Me
End Sub
Private Sub LoadMenuList()

    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    Dim z           As Integer
    Dim osp         As VB6MousePointer
    
    osp = GetMousePointer
    rsOpen = False
    On Error GoTo LMC_ERR
    
    Me.lstMenu.clear
    rsSQL = "select * from secObjects " & _
        "where obj_type=0 order by obj_default_desc"
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    
    z = 0
    With rs
        Do Until .EOF
            Me.lstMenu.AddItem ![obj_default_desc] & _
                    " (" & ![obj_id] & ")"
            If ![obj_id] = gSelected_MenuDef Then
                z = Me.lstMenu.ListCount - 1
            End If
            .MoveNext
        Loop
    End With
    If Me.lstMenu.ListCount > 0 Then
        If z > 0 Then
            Me.lstMenu.ListIndex = z
        Else
            Me.lstMenu.ListIndex = 0
        End If
    End If
LMC_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LMC_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LMC_END
End Sub
Private Function GetIdxPart(strOptString As String) As Long
    Dim l   As Long
    Dim b   As Long
    Dim i   As Long
    Dim x   As String
    
    On Error Resume Next
    
    GetIdxPart = 0
    x = Trim$(strOptString)
    l = Len(x)
    If l > 0 Then
        i = l - 2
        b = 0
        Do Until b > 0 Or i < 1
            If mId$(x, i, 1) = "(" Then
                b = i
            Else
                i = i - 1
            End If
        Loop
        If b > 0 Then
            GetIdxPart = CLng(mId$(x, b + 1, l - (b + 1)))
        End If
    End If
End Function

