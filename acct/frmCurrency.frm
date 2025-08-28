VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmCurrency 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   " Currency"
   ClientHeight    =   7305
   ClientLeft      =   2385
   ClientTop       =   1575
   ClientWidth     =   8310
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7305
   ScaleWidth      =   8310
   ShowInTaskbar   =   0   'False
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   495
      Left            =   0
      ScaleHeight     =   495
      ScaleWidth      =   8310
      TabIndex        =   13
      Top             =   6810
      Width           =   8310
      Begin VB.CommandButton cmd 
         Caption         =   "&Close"
         Height          =   375
         Left            =   6120
         TabIndex        =   11
         Top             =   0
         Width           =   1095
      End
   End
   Begin VB.Frame fra 
      Height          =   6495
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   8055
      Begin VB.CommandButton optSel 
         Caption         =   "&Delete Base Cur"
         Height          =   255
         Index           =   1
         Left            =   2880
         TabIndex        =   9
         Top             =   5760
         Width           =   1335
      End
      Begin VB.ComboBox cmbType 
         Height          =   315
         Left            =   1920
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   240
         Width           =   3615
      End
      Begin VB.ComboBox cmbCode 
         Height          =   315
         Left            =   1920
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   960
         Width           =   3615
      End
      Begin VB.ComboBox cmbBase 
         Height          =   315
         Left            =   1920
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   600
         Width           =   3615
      End
      Begin VB.CommandButton optSel 
         Caption         =   "&Modify Foreign"
         Height          =   255
         Index           =   2
         Left            =   4680
         TabIndex        =   10
         Top             =   5760
         Width           =   1335
      End
      Begin VB.CommandButton optSel 
         Caption         =   "&Add Base Cur"
         Height          =   255
         Index           =   0
         Left            =   1080
         TabIndex        =   8
         Top             =   5760
         Width           =   1335
      End
      Begin MSFlexGridLib.MSFlexGrid grdCur 
         Height          =   4215
         Left            =   120
         TabIndex        =   7
         Top             =   1440
         Width           =   7845
         _ExtentX        =   13838
         _ExtentY        =   7435
         _Version        =   393216
         FixedCols       =   0
         AllowUserResizing=   3
      End
      Begin VB.Label lbl 
         Caption         =   "Currency Type:"
         Height          =   255
         Index           =   1
         Left            =   720
         TabIndex        =   1
         Top             =   240
         Width           =   1215
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Foreign Currency:"
         Height          =   255
         Index           =   2
         Left            =   480
         TabIndex        =   5
         Top             =   960
         Width           =   1335
      End
      Begin VB.Label lbl 
         Caption         =   "Base Currency:"
         Height          =   255
         Index           =   0
         Left            =   720
         TabIndex        =   3
         Top             =   600
         Width           =   1095
      End
      Begin VB.Label lblNote 
         Caption         =   "Note:  All exchange rates are entered as base units for each foreign unit."
         Height          =   255
         Left            =   240
         TabIndex        =   12
         Top             =   6120
         Width           =   6735
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Print"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu optmnu 
         Caption         =   "&Add Base Currency..."
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Delete Base Currency"
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Modify Foreign..."
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmCurrency"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' KT 08032016 - APP-3615 - Captains Choice Currency Rates
Dim Loading             As Boolean
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean

Private Sub btnsel_Click(Index As Integer)
    flemnu_Click (Index)
End Sub
Private Sub cmbBase_Click()
    Dim txtSQL$
    txtSQL$ = "SELECT DISTINCT 0, currency_code + '-' + description FROM curr WHERE base_currency ='" & mId(cmbBase.List(cmbBase.ListIndex), 1, InStr(1, cmbBase.List(cmbBase.ListIndex), "-") - 1) & "' AND exchange <> 1.00 ORDER by currency_code + '-' + description"
    Call LoadBox_wText(cmbCode, txtSQL, 0, vALL)
End Sub
Private Sub cmbCode_Click()
    Call loadCurr
End Sub
Private Sub cmbType_Click()
    Dim txtSQL$
    'load Base
    txtSQL$ = "SELECT DISTINCT 0, currency_code + '-' + description FROM curr WHERE base_currency = currency_code AND currency_type = " & cmbType.ItemData(cmbType.ListIndex) & " ORDER by currency_code + '-' + description "
    Call LoadBox(cmbBase, txtSQL, 0)
End Sub
Private Sub cmd_Click()
    Unload Me
End Sub
Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$
Dim i As Integer
Dim frmTxt As String
Dim frmGrpTxt$
Dim sort() As String
Dim rptName As String
Dim rptTitle As String
Dim param() As String
Dim subfrmTxt() As String

    On Error GoTo rpterr
    
    Select Case Index
    Case 0:         'Print
        ReDim param(0)
        ReDim sort(0)
        ReDim subfrmTxt(0)
        frmGrpTxt = ""
        frmTxt = ""
        rptName = gRPTDIR & "currency.rpt"
        rptTitle = "Currencies"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    Case 2:         'Close
         Unload Me
       
    End Select
    Exit Sub
rpterr:
    Ehandler Err.Number, Err.Description
End Sub
Private Sub Form_Activate()
    If Loading Then
        Call loadCurr
        Loading = False
    End If
    On Error Resume Next
    
    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If
    
    Me.optmnu(0).enabled = prvModify
    Me.optmnu(2).enabled = prvModify
    Me.optmnu(1).enabled = prvDelete
    Me.optsel(0).enabled = prvModify
    Me.optsel(2).enabled = prvModify
    Me.optsel(1).enabled = prvDelete
    
End Sub

Private Sub Form_Load()
Dim txtSQL$
Dim rcds&

    Loading = True
    grdCur.Cols = 6
    grdCur.ColWidth(0) = 900
    grdCur.ColWidth(1) = 1000
    grdCur.ColWidth(2) = 2200
    grdCur.ColWidth(3) = 1200
    grdCur.ColWidth(4) = 1300
    grdCur.ColWidth(5) = 1300
    
    grdCur.row = 0
    grdCur.TextMatrix(0, 0) = "BaseCode"
    grdCur.TextMatrix(0, 1) = "ForeignCode"
    grdCur.TextMatrix(0, 2) = "Description"
    grdCur.TextMatrix(0, 3) = "Exchange Rate"
    grdCur.TextMatrix(0, 4) = "Begin Date"
    grdCur.TextMatrix(0, 5) = "Sage Code"
    
    cmbType.AddItem "Daily Currency"
    cmbType.ItemData(cmbType.NewIndex) = 1
    cmbType.AddItem "Product Currency"
    cmbType.ItemData(cmbType.NewIndex) = 2
    cmbType.AddItem "Future Currency"
    cmbType.ItemData(cmbType.NewIndex) = 3
    cmbType.ListIndex = 0

    
End Sub
Private Sub grdCur_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
    If Button = vbRightButton Then
        PopupMenu mnu(1)
    End If
End Sub
Private Sub optmnu_Click(Index As Integer)
Dim txtSQL$
Dim i As Integer
Dim j As Integer
Dim iType As Integer
Dim Scode As String
Dim sDesc As String
Dim sType As String
Dim sSageCode As String
Dim m   As VbMsgBoxResult
Dim cib As New clsInputBox

    Select Case Index
    Case 0:     'Add Base
        gMODIFY = False
        With cib
            .BoxCaption = "Add Base Currency"
            .BoxPromptText = "Please Add Base Currency Code (3 characters) :"
            .BoxDataType = ibxText
            .ShowDataTypeDescription = False
            .ConvertUppercase = True
            .TextLengthMax = 3
            .TextLengthMin = 3
            .UseTextLengthRange = True
            .InputBoxValue "", Scode, m
        End With
        If m = vbCancel Then Exit Sub
        
        txtSQL$ = "SELECT DISTINCT description, SageCode FROM curr WHERE currency_code = '" & Scode & "' order by SageCode desc"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            sDesc = RECSET(0)("description")
            If RECSET(0)("SageCode") <> vbNull Then
                grdCur.TextMatrix(grdCur.row, 5) = RECSET(0)("SageCode")
            Else
                grdCur.TextMatrix(grdCur.row, 5) = " "
            End If
        Else
            With cib
                .Initialise
                .BoxCaption = "Add Base Currency"
                .BoxPromptText = "Please Type a Description :"
                .BoxDataType = ibxText
                .TextLengthMax = 50
                .TextLengthMin = 1
                .UseTextLengthRange = True
                .ShowDataTypeDescription = False
                .InputBoxValue "", sDesc, m
            End With
            If m = vbCancel Then Exit Sub
            
            sDesc = FixQuote(sDesc)
            With cib
                .Initialise
                .BoxCaption = "Add Base Currency"
                .BoxPromptText = "Please Specify Base Currency Type [1 - Daily, 2 - Product , 3 - Future] :"
                .BoxDataType = ibxInteger
                .NumericMax = 3
                .NumericMin = 1
                .UseNumericRange = True
                .ShowDataTypeDescription = False
                .InputBoxValue 1, sType, m
            End With
            If m = vbCancel Then Exit Sub
            
            iType = CInt(sType)
            If sType = 1 Then
                sType = "Daily"
            ElseIf sType = 2 Then
                sType = "Product"
            ElseIf sType = 3 Then
                sType = "Future"
            End If

            With cib
                .Initialise
                .BoxCaption = "Add Base Currency"
                .BoxPromptText = "Please Type a Sage Code :"
                .BoxDataType = ibxText
                .TextLengthMax = 3
                .TextLengthMin = 1
                .UseTextLengthRange = True
                .ShowDataTypeDescription = False
                .InputBoxValue "", sSageCode, m
            End With
            If m = vbCancel Then Exit Sub
        End If
                
        txtSQL$ = "SELECT * FROM curr WHERE base_currency = '" & Scode & "'"
        txtSQL$ = txtSQL$ & " AND currency_code = '" & Scode & "' AND currency_type = " & iType & ""
        If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
            MsgBox "[" & Scode & "] is already exist as " & sType & " Base Currency"
            Exit Sub
        Else
            txtSQL$ = "INSERT INTO curr(base_currency, currency_code, description, exchange, curr_start_date, currency_type, SageCode) VALUES"
            txtSQL$ = txtSQL$ & " ( '" & Scode & "', '" & Scode & "',"
            txtSQL$ = txtSQL$ & " '" & sDesc & "',"
            txtSQL$ = txtSQL$ & " 1.0, '1 JAN 1900', " & iType & ",'" & sSageCode & "')"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) > 0 Then
                txtSQL$ = "SELECT DISTINCT 0, currency_code + '-' + description FROM curr WHERE exchange = 1.00 ORDER by currency_code + '-' + description "
                Call LoadBox(cmbBase, txtSQL, 0)
                Call loadCurr
            End If
        End If
    Case 1: 'Delete base
        gMODIFY = False
        If MsgBox("Are you sure to delete base " & cmbType.List(cmbType.ListIndex) & " [" & cmbBase.List(cmbBase.ListIndex) & "]", vbYesNo, GetAppTitle) = vbYes Then
            txtSQL$ = "DELETE FROM curr WHERE base_currency = '" & mId(cmbBase.List(cmbBase.ListIndex), 1, InStr(1, cmbBase.List(cmbBase.ListIndex), "-") - 1) & "'"
            txtSQL$ = txtSQL$ & " AND currency_type = " & cmbType.ItemData(cmbType.ListIndex) & ""
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) > 0 Then
                'load cboBase
                txtSQL$ = "SELECT DISTINCT 0, currency_code + '-' + description FROM curr WHERE exchange = 1.00 ORDER by currency_code + '-' + description "
                Call LoadBox(cmbBase, txtSQL, 0)
                Call loadCurr
            End If
        Else
            Exit Sub
        End If
    
    Case 2: 'modify
        gMODIFY = True
        LoadVBForm frmAddCurr
        frmAddCurr.txtNew(0).Tag = mId(cmbBase.List(cmbBase.ListIndex), 1, InStr(1, cmbBase.List(cmbBase.ListIndex), "-") - 1)
        frmAddCurr.txtNew(1).Tag = mId(cmbBase.List(cmbBase.ListIndex), InStr(1, cmbBase.List(cmbBase.ListIndex), "-") + 1, Len(cmbBase.List(cmbBase.ListIndex)))
        frmAddCurr.cmbType.Tag = cmbType.ListIndex
        frmAddCurr.Show vbModal
        Call loadCurr
    End Select
    
End Sub
Private Sub optsel_Click(Index As Integer)
    optmnu_Click (Index)
End Sub
Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)
    If Index = 0 Then
       'change keystroke to uppercase
        KeyAscii = cv.UCaseAscii(KeyAscii)
    End If
End Sub
Private Sub loadCurr()
Dim txtSQL$
Dim rcds&
Dim i As Integer
    txtSQL$ = "SELECT base_currency, currency_code, description, exchange,currency_type, curr_start_date, SageCode"
    txtSQL$ = txtSQL$ & " FROM curr"
    txtSQL$ = txtSQL$ & " WHERE base_currency = '" & mId(cmbBase.List(cmbBase.ListIndex), 1, InStr(1, cmbBase.List(cmbBase.ListIndex), "-") - 1) & "'"
    If cmbCode.List(cmbCode.ListIndex) <> vALL Then
        txtSQL$ = txtSQL$ & " AND currency_code = '" & mId(cmbCode.List(cmbCode.ListIndex), 1, InStr(1, cmbCode.List(cmbCode.ListIndex), "-") - 1) & "'"
    End If
    txtSQL$ = txtSQL$ & " AND currency_type = " & cmbType.ItemData(cmbType.ListIndex) & ""
    txtSQL$ = txtSQL$ & " ORDER BY currency_code, curr_start_date"
    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
    If rcds& <= 0 Then
        grdCur.clear
        For i = 1 To grdCur.Rows - 1
            grdCur.RowData(i) = 0
        Next i
        grdCur.Rows = 1
        grdCur.row = 0
        grdCur.row = 0
        grdCur.TextMatrix(0, 0) = "Base Code"
        grdCur.TextMatrix(0, 1) = "Foreign Code"
        grdCur.TextMatrix(0, 2) = "Description"
        grdCur.TextMatrix(0, 3) = "Exchange Rate"
        grdCur.TextMatrix(0, 4) = "Begin Date"
        grdCur.TextMatrix(0, 5) = "Sage Code"
        Exit Sub
    Else
        RECSET(0).MoveFirst
        grdCur.clear
        grdCur.Rows = rcds& + grdCur.FixedRows
        grdCur.row = 0
        grdCur.row = 0
        grdCur.TextMatrix(0, 0) = "Base Code"
        grdCur.TextMatrix(0, 1) = "Foreign Code"
        grdCur.TextMatrix(0, 2) = "Description"
        grdCur.TextMatrix(0, 3) = "Exchange Rate"
        grdCur.TextMatrix(0, 4) = "Begin Date"
        grdCur.TextMatrix(0, 5) = "Sage Code"
        Do Until RECSET(0).EOF
            grdCur.row = grdCur.row + 1
            grdCur.col = 0
            grdCur.TextMatrix(grdCur.row, 0) = RECSET(0)("base_currency")
            grdCur.col = 1
            grdCur.TextMatrix(grdCur.row, 1) = RECSET(0)("currency_code")
            grdCur.col = 2
            grdCur.TextMatrix(grdCur.row, 2) = RECSET(0)("description")
            grdCur.CellAlignment = flexAlignLeftCenter
            grdCur.col = 3
            grdCur.TextMatrix(grdCur.row, 3) = Format(RECSET(0)("exchange"), "#0.00000000")
            grdCur.CellAlignment = flexAlignRightCenter
            grdCur.col = 4
            grdCur.TextMatrix(grdCur.row, 4) = Format(RECSET(0)("curr_start_date"), gDateFmt)
            grdCur.CellAlignment = flexAlignLeftCenter
            grdCur.CellAlignment = flexAlignLeftCenter
            grdCur.RowData(grdCur.row) = RECSET(0)("currency_type")
            grdCur.col = 5
            If RECSET(0)("SageCode") <> vbNull Then
                grdCur.TextMatrix(grdCur.row, 5) = RECSET(0)("SageCode")
            Else
                grdCur.TextMatrix(grdCur.row, 5) = " "
            End If
            RECSET(0).MoveNext
        Loop
    End If
    'make first data cell the active cell
    grdCur.row = 1
    grdCur.col = 1
    
End Sub

