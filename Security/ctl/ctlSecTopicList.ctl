VERSION 5.00
Begin VB.UserControl ctlSecTopicList 
   ClientHeight    =   1290
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   3330
   ScaleHeight     =   1290
   ScaleWidth      =   3330
   Begin VB.ListBox lstTopics 
      Height          =   840
      Left            =   0
      TabIndex        =   0
      Top             =   360
      Width           =   3255
   End
   Begin VB.Label Label1 
      Caption         =   "Topics"
      Height          =   375
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   2295
   End
End
Attribute VB_Name = "ctlSecTopicList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private objRS       As ADODB.Recordset

Property Let LoadMenuData(strConnString As String)
    LoadObjects strConnString
    loadListBox
End Property
Property Get SelectedItemText() As String
    Dim i   As Integer
    Dim b   As Boolean
    Dim x   As String
    
    x = ""
    b = False
    i = 0
    On Error Resume Next
    
    With lstTopics
        Do Until b Or i > .ListCount - 1
            If .selected(i) Then
                b = True
                x = .List(i)
            Else
                i = i + 1
            End If
        Loop
    End With
    SelectedItemText = x
End Property
Property Get SelectedItemIndex() As String
    Dim i   As Integer
    Dim b   As Boolean
    Dim x   As Integer
    
    x = -1
    b = False
    i = 0
    On Error Resume Next
    
    With lstTopics
        Do Until b Or i > .ListCount - 1
            If .selected(i) Then
                b = True
                x = i
            Else
                i = i + 1
            End If
        Loop
    End With
    SelectedItemIndex = CStr(x)
End Property
Property Let SetSelectedItem(Index As String)
    Dim i       As Integer
    On Error Resume Next
    i = CInt(Val(Index))
    With lstTopics
        If (i > -1) And i < (.ListCount + 1) Then
            .selected(i) = True
        End If
    End With
End Property
Property Let ClearSelectedItem(Index As String)
    Dim i       As Integer
    On Error Resume Next
    i = CInt(Val(Index))
    With lstTopics
        If (i > -1) And i < (.ListCount + 1) Then
            .selected(i) = False
        End If
    End With
End Property

Private Sub UserControl_Resize()
    On Error Resume Next
    With lstTopics
        .height = ScaleHeight - (Label1.height + 50)
        .width = width
    End With
End Sub
Private Sub LoadObjects(strConnString As String)

    Dim db          As ADODB.Connection
    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    Dim f           As ADODB.Field
    Dim osp         As VB6MousePointer
    
    osp = GetMousePointer
    rsOpen = False
    On Error GoTo LO_ERR
    
    Set db = New ADODB.Connection
    db.Open strConnString
    Set rs = New ADODB.Recordset
    Set objRS = New ADODB.Recordset
    rsSQL = "select * from vw_secObjectView " & _
        "where obj_type=2 " & _
        "and disabled=0 " & _
        "order by obj_default_desc"
    SetMousePointer vb6Hourglass
    
    rs.Open rsSQL, gDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    
    With rs
        For Each f In .Fields
            objRS.Fields.Append f.Name, f.Type, f.DefinedSize, adFldMayBeNull
        Next
        objRS.Open
        Do Until .EOF
            objRS.AddNew
            For Each f In .Fields
                objRS.Fields(f.Name).Value = f.Value
            Next
            objRS.Update
            .MoveNext
        Loop
    End With
    
LO_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    db.Close
    Set db = Nothing
    Exit Sub
LO_ERR:
    MsgBox "ctlSecTopicList - Data LoadVBForm error " & Err.Number & vbCrLf & vbCrLf & _
        Err.Description, vbInformation, GetAppTitle
    GoTo LO_END
End Sub
Private Sub loadListBox()

    Dim iTxt        As String
    Dim osp         As VB6MousePointer
    
    osp = GetMousePointer
    On Error GoTo LMC_ERR
    
    lstTopics.clear
    With objRS
        .MoveFirst
        Do Until .EOF
            iTxt = ![obj_default_desc] & " (" & ![obj_id] & ")"
            lstTopics.AddItem iTxt
            .MoveNext
        Loop
    End With
    
LMC_END:
    On Error Resume Next
    SetMousePointer osp
    Exit Sub
LMC_ERR:
    MsgBox "ctlSecTopicList - Data list LoadVBForm error " & Err.Number & vbCrLf & vbCrLf & _
        Err.Description, vbInformation, GetAppTitle
    GoTo LMC_END
End Sub



