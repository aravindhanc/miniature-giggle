VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.UserControl ctlSecObjectList 
   ClientHeight    =   2025
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   3855
   ScaleHeight     =   2025
   ScaleWidth      =   3855
   ToolboxBitmap   =   "ctlSecObjectList.ctx":0000
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   1920
      Top             =   240
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   393216
   End
   Begin VB.ListBox lstObj 
      DragIcon        =   "ctlSecObjectList.ctx":0312
      ForeColor       =   &H00400000&
      Height          =   1230
      Left            =   120
      MultiSelect     =   2  'Extended
      TabIndex        =   2
      Top             =   600
      Width           =   3615
   End
   Begin VB.TextBox txtButtonKey 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   480
      TabIndex        =   1
      Text            =   "Text1"
      Top             =   120
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.ComboBox cmbLetter 
      Height          =   315
      Left            =   3000
      TabIndex        =   0
      Text            =   "Combo1"
      Top             =   120
      Width           =   735
   End
   Begin MSComctlLib.Toolbar bBar 
      Height          =   390
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   688
      ButtonWidth     =   609
      ButtonHeight    =   582
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   4
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "allobjects"
            Object.ToolTipText     =   "All Objects"
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "form"
            Object.ToolTipText     =   "List Forms"
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "report"
            Object.ToolTipText     =   "List Reports"
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "application"
            Object.ToolTipText     =   "List Modules/Applications"
         EndProperty
      EndProperty
   End
   Begin VB.Label lblObject 
      Caption         =   "All Objects"
      Height          =   255
      Left            =   1680
      TabIndex        =   4
      Top             =   120
      Width           =   975
   End
End
Attribute VB_Name = "ctlSecObjectList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private db              As ADODB.Connection
Private dbConnStr       As String
Private objRS           As ADODB.Recordset
Private defMenuImage    As Integer
Private bclickIDX       As Integer

Enum objectLoadType
    loadDataObject = 1
    loadListObject = 2
    loadBoth = 3
End Enum
Dim objectLoadType      As Long

'===========================================================

Property Let OpenConnection(connString As String)

    On Error Resume Next
    Set db = New ADODB.Connection
    db.Open connString
    If Err <> 0 Then
        Ehandler Err.Number, Err.Description, _
            "Error in ActiveX Control: ctlSecObjectList"
    End If
End Property
Property Let SetFormObjects(typeToLoad As objectLoadType)
    If typeToLoad = loadDataObject Or typeToLoad = loadBoth Then
        LoadDBObjects
    End If
    If typeToLoad = loadListObject Or typeToLoad = loadBoth Then
        ShowListFromButton "xyzzyPLUGH"
    End If
End Property
Property Let SetCtlButtonImages(strFLDRName As String)
    LoadGlobalImages strFLDRName
    SetCommandButtons
End Property
Property Get SelectedItemText() As String
    Dim i   As Integer
    Dim b   As Boolean
    Dim x   As String
    
    x = ""
    b = False
    i = 0
    On Error Resume Next
    
    With lstObj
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
    
    With lstObj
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
    With lstObj
        If (i > -1) And i < (.ListCount + 1) Then
            .selected(i) = True
        End If
    End With
End Property
Property Let ClearSelectedItem(Index As String)
    Dim i       As Integer
    On Error Resume Next
    i = CInt(Val(Index))
    With lstObj
        If (i > -1) And i < (.ListCount + 1) Then
            .selected(i) = False
        End If
    End With
End Property


'============================================================
Private Sub UserControl_Initialize()
    Dim i   As Integer
    txtButtonKey.Text = "xyzzyPLUGH"
    With cmbLetter
        .clear
        .AddItem " All"
        For i = 65 To 90
            .AddItem Chr(i)
        Next i
        .ListIndex = 0
    End With
End Sub
Private Sub cmbLetter_Click()
    If txtButtonKey.Text <> "xyzzyPLUGH" Then ShowListFromButton txtButtonKey.Text
End Sub
Private Sub bBar_ButtonClick(ByVal Button As MSComctlLib.Button)
    txtButtonKey.Text = Button.Key
    ShowListFromButton Button.Key
End Sub
Private Sub SetCommandButtons()
    
    Dim btn         As Button
    Dim bIdx        As Integer
    Dim bk          As String
    Dim i           As Integer
    
    On Error Resume Next
    bIdx = 0
    Set bBar.ImageList = ImageList1
    For i = 1 To bBar.Buttons.Count
        bk = bBar.Buttons(i).Key
        bBar.Buttons(i).Image = _
            ImageList1.ListImages(bk).Index
        bIdx = bIdx + 1
    Next i
End Sub
Private Sub LoadGlobalImages(strFLDR As String)

    Dim pIdx        As Integer
    Dim i           As Integer
    Dim j           As Integer
    
    On Error GoTo LIL_ERR
    
    pIdx = 1
    ImageList1.ListImages.clear

    LII strFLDR, pIdx, "report", "report.bmp"
    LII strFLDR, pIdx, "form", "form.bmp"
    LII strFLDR, pIdx, "application", "apps.bmp"
    LII strFLDR, pIdx, "allobjects", "shape.bmp"
    defMenuImage = pIdx

LIL_END:
    Exit Sub
LIL_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LIL_END
End Sub
Private Sub LII(strFolder As String, pIdx As Integer, pKey As String, pTxt As String)
    Dim x       As String
    Dim i       As Long
    
    On Error Resume Next

    x = strFolder & pTxt
    i = Len(Dir(x))
    ImageList1.ListImages.Add _
        pIdx, pKey, LoadPicture(x)
    If Err <> 0 Then
        Ehandler Err.Number, Err.Description
    Else
        pIdx = pIdx + 1
    End If
End Sub
Private Sub LoadDBObjects()

    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    Dim f           As ADODB.Field
    Dim osp         As VB6MousePointer
    
    osp = GetMousePointer
    rsOpen = False
    On Error GoTo LO_ERR
    
    Set rs = New ADODB.Recordset
    Set objRS = New ADODB.Recordset
    rsSQL = "select * from vw_secObjectView " & _
        "where obj_type between 3 and 5 " & _
        "and disabled=0 " & _
        "order by obj_type, obj_default_desc"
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
    Exit Sub
LO_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LO_END
End Sub
Private Sub ShowListFromButton(strKey As String)
    Dim i   As Long
    Dim c   As String
    
    i = -1
    c = "All Objects"
    Select Case strKey
        Case "form"
            i = 3
            c = "Forms"
        Case "report"
            i = 4
            c = "Reports"
        Case "module", "application"
            i = 5
            c = "Modules"
    End Select
    lblObject.Caption = c
    bclickIDX = i
    SetObjectList
End Sub
Private Sub SetObjectList()

    Dim x           As String
    Dim n           As Long
    Dim b           As Boolean
    Dim osp         As VB6MousePointer
    
    osp = GetMousePointer
    lstObj.clear
    n = bclickIDX  '1st object is all objects
    On Error GoTo SOL_ERR

    With objRS
        .MoveFirst
        Do Until .EOF
        
            b = True
            x = ![obj_default_desc]
            
            If ![obj_type] < 1 Then b = False
            If b Then
                If n > 0 And (![obj_type] <> n) Then b = False
            End If
            If b Then
                If cmbLetter.ListIndex > 0 Then
                    If UCase$(Left$(x, 1)) <> cmbLetter.Text Then b = False
                End If
            End If
            
            If b Then
                If n < 0 Then x = x & ", " & ![ObjectType]
                x = x & " (" & ![obj_id] & ")"
                lstObj.AddItem x
            End If
            
            .MoveNext
        Loop
    End With
    
SOL_END:
    On Error Resume Next
    SetMousePointer osp
    Exit Sub
SOL_ERR:
    Ehandler Err.Number, Err.Description
    GoTo SOL_END
End Sub
Private Sub Ehandler(erNum As Long, erTxt As String, _
            Optional optMsgTxt As String)
    
    Dim aObj            As ADODB.error
    
    Dim aTxt            As String
    Dim eTxt            As String
    Dim mTxt            As String
    Dim a               As Long
    Dim aec             As Long
    Dim e               As Long
    Dim i               As Long
    Dim x               As String
    Dim omp             As VB6MousePointer
    
    omp = GetMousePointer
    SetMousePointer vb6Normal
    e = 0
    a = 0
    aec = 0
    eTxt = ""
    aTxt = ""
    mTxt = ""
    
    On Error Resume Next    'We don't want to error in here
    
    If Not IsMissing(optMsgTxt) Then
        mTxt = Trim$(optMsgTxt)
    End If
    
    a = db.Errors.Count
    e = erNum
    If e <> 0 Then
        eTxt = "(" & e & ") " & Trim$(erTxt)
    End If

    If a > 0 Then
        aTxt = "ADO Errors:"
        For Each aObj In db.Errors
            i = aObj.Number
            x = Trim$(aObj.Description)
            If i <> 0 And i <> e Then
                aTxt = aTxt & vbCrLf
                aTxt = aTxt & "(" & i & ") " & x
                aec = aec + 1
            End If
        Next
    End If
    
    x = ""
    If Len(mTxt) > 0 Then
        x = mTxt & vbCrLf & vbCrLf
    End If
    If e <> 0 Then x = x & eTxt
    If aec > 0 Then
        If e > 0 Then x = x & vbCrLf & vbCrLf
        x = x & aTxt
    End If
    
    Ehandler Err.Number, Err.Description
    SetMousePointer omp
    
End Sub
Private Sub UserControl_Resize()
    On Error Resume Next
    With lstObj
        .width = width - 150
        .height = height - (bBar.height + bBar.Top + 50)
    End With
End Sub
Private Sub UserControl_Terminate()
    Set objRS = Nothing
End Sub
