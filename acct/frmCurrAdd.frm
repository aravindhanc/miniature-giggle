VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmAddCurr 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   " "
   ClientHeight    =   7485
   ClientLeft      =   1590
   ClientTop       =   1020
   ClientWidth     =   8310
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7485
   ScaleWidth      =   8310
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdOpt 
      Caption         =   "&Remove"
      Height          =   255
      Index           =   1
      Left            =   4920
      TabIndex        =   8
      Top             =   6240
      Width           =   1095
   End
   Begin VB.CommandButton cmdOpt 
      Caption         =   "&Add"
      Height          =   255
      Index           =   0
      Left            =   2520
      TabIndex        =   7
      Top             =   6240
      Width           =   1095
   End
   Begin MSFlexGridLib.MSFlexGrid grdCur 
      Height          =   4335
      Left            =   120
      TabIndex        =   6
      Top             =   1800
      Width           =   8055
      _ExtentX        =   14208
      _ExtentY        =   7646
      _Version        =   393216
      FixedCols       =   0
      RowHeightMin    =   20
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   0
      ScaleHeight     =   615
      ScaleWidth      =   8310
      TabIndex        =   11
      Top             =   6870
      Width           =   8310
      Begin VB.CommandButton cmd 
         Caption         =   "&Close"
         Height          =   375
         Index           =   1
         Left            =   7080
         TabIndex        =   10
         Top             =   120
         Width           =   1095
      End
      Begin VB.CommandButton cmd 
         Caption         =   "&Save"
         Height          =   375
         Index           =   0
         Left            =   5760
         TabIndex        =   9
         Top             =   120
         Width           =   1095
      End
   End
   Begin VB.Frame fra 
      Caption         =   "Currency Code / Description:"
      Height          =   1095
      Left            =   120
      TabIndex        =   0
      Top             =   600
      Width           =   8055
      Begin VB.ComboBox cmbType 
         Height          =   315
         Left            =   2400
         TabIndex        =   2
         Text            =   "cmbType"
         Top             =   240
         Width           =   3495
      End
      Begin VB.TextBox txtNew 
         Height          =   315
         Index           =   0
         Left            =   2400
         MaxLength       =   3
         TabIndex        =   4
         Top             =   600
         Width           =   975
      End
      Begin VB.TextBox txtNew 
         Height          =   315
         Index           =   1
         Left            =   3360
         MaxLength       =   30
         TabIndex        =   5
         Top             =   600
         Width           =   2535
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Type:"
         Height          =   255
         Left            =   1800
         TabIndex        =   1
         Top             =   240
         Width           =   495
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Code / Description:"
         Height          =   255
         Index           =   2
         Left            =   840
         TabIndex        =   3
         Top             =   600
         Width           =   1455
      End
   End
   Begin VB.Label Label2 
      Caption         =   "IMPORTANT - Exchange rates MUST exist for both ways. eg  AUD -> NZD 1.10     and     NZD -> AUD 0.90"
      ForeColor       =   &H00004080&
      Height          =   375
      Left            =   240
      TabIndex        =   13
      Top             =   120
      Width           =   7815
   End
   Begin VB.Label lblNote 
      Caption         =   "Note:  All exchange rates should be entered as base units for each foreign unit."
      Height          =   255
      Left            =   120
      TabIndex        =   12
      Top             =   6600
      Width           =   5775
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Save"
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
      Caption         =   "&Option"
      Index           =   1
      Begin VB.Menu optmnu 
         Caption         =   "&Add"
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Remove"
         Index           =   1
      End
   End
End
Attribute VB_Name = "frmAddCurr"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' KT 08032016 - APP-3615 - Captains Choice Currency Rates
Dim Loading As Boolean

Private Sub cmd_Click(Index As Integer)

     Call flemnu_Click(Index)
     
End Sub

Private Sub cmdOpt_Click(Index As Integer)
    Call optmnu_Click(Index)
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$
Dim sCur_Code   As String
Dim sCur_Desc   As String
Dim i           As Integer
Dim j           As Integer
    
    For i = 1 To grdCur.Rows - 1
        If Len(grdCur.TextMatrix(i, 1)) > 0 Then
            If grdCur.TextMatrix(i, 1) = grdCur.TextMatrix(i, 2) Then
                MsgBox "Please remove row " & i & " For Foreing And Base Codes " & grdCur.TextMatrix(i, 2) & " before saving. You cannot save base currency here", vbOKOnly, GetAppTitle
                Exit Sub
            End If
        End If
        If cmbType.ListIndex = 0 Then
            For j = i + 1 To grdCur.Rows - 1
                If Trim$(grdCur.TextMatrix(i, 1)) = Trim$(grdCur.TextMatrix(j, 1)) Then
                    MsgBox "Daily Currencies can only Accept one Foreign Currency for each Base Currency.  Please Remove the 2nd [" & grdCur.TextMatrix(j, 1) & "] before Saving.", vbExclamation, GetAppTitle
                    Exit Sub
                End If
            Next j
        End If
    Next i

    Select Case Index
    Case 0:         'Save
        gDB.BeginTrans
        txtSQL$ = "DELETE FROM curr WHERE base_currency = '" & Trim$(txtNew(0).Text) & "' "
        txtSQL$ = txtSQL$ & " AND currency_type = " & cmbType.ListIndex + 1 & ""
        txtSQL$ = txtSQL$ & " AND base_currency <> currency_code"
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            gDB.RollbackTrans
            Exit Sub
        End If
        If Len(grdCur.TextMatrix(1, 1)) > 0 Then
            For i = 1 To grdCur.Rows - 1
                txtSQL$ = "INSERT INTO curr (base_currency, currency_code, description, exchange, curr_start_date, currency_type, SageCode)"
                txtSQL$ = txtSQL$ & " VALUES ('" & Trim$(grdCur.TextMatrix(i, 0)) & "', '" & Trim$(grdCur.TextMatrix(i, 1)) & "',"
                txtSQL$ = txtSQL$ & " '" & FixQuote(Trim$(grdCur.TextMatrix(i, 2))) & "', " & Val(grdCur.TextMatrix(i, 3)) & ","
                If Len(Trim$(grdCur.TextMatrix(i, 4))) <= 0 Then
                    txtSQL$ = txtSQL$ & " '" & Format(Now, gDateFmt) & "',"
                Else
                    txtSQL$ = txtSQL$ & " '" & Trim$(grdCur.TextMatrix(i, 4)) & "',"
                End If
                txtSQL$ = txtSQL$ & " " & cmbType.ListIndex + 1
                txtSQL$ = txtSQL$ & ", '" & Trim$(grdCur.TextMatrix(i, 5)) & "')"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
            Next i
        End If
        gDB.CommitTrans
        Call MsgBox("Your data was successfully saved.", vbOKOnly, GetAppTitle)
        Unload frmAddCurr
        Set frmAddCurr = Nothing
        
    Case 1: 'close
        Unload Me
            
    End Select
    
End Sub

Private Sub Form_Activate()
    
    If Loading Then
        frmAddCurr.Caption = "Modify Currency"
        txtNew(0).Text = txtNew(0).Tag
        txtNew(1).Text = txtNew(1).Tag
        Call ChooseItem(cmbType, CInt(cmbType.Tag))
        cmbType.enabled = False
        txtNew(0).enabled = False
        txtNew(1).enabled = False
        Call loadCurr
        
        Loading = False
    End If
    
End Sub

Private Sub Form_Load()
Dim txtSQL$
Dim rcds&
    Loading = True
    gMODIFY = True
    txtNew(0).enabled = True
    txtNew(1).enabled = True
    
    cmbType.AddItem "Daily"
    cmbType.ItemData(cmbType.NewIndex) = 0
    cmbType.AddItem "Product"
    cmbType.ItemData(cmbType.NewIndex) = 1
    cmbType.AddItem "Future"
    cmbType.ItemData(cmbType.NewIndex) = 2
    cmbType.ListIndex = 0
    
    grdCur.RowHeightMin = 315
    grdCur.Cols = 6
    grdCur.ColWidth(0) = 950
    grdCur.ColWidth(1) = 1200
    grdCur.ColWidth(2) = 2000
    grdCur.ColWidth(3) = 1200
    grdCur.ColWidth(4) = 1500
    grdCur.ColWidth(5) = 1500
    
    grdCur.row = 0
    grdCur.TextMatrix(0, 0) = "BaseCode"
    grdCur.TextMatrix(0, 1) = "ForeignCode"
    grdCur.TextMatrix(0, 2) = "Description"
    grdCur.TextMatrix(0, 3) = "Exchange Rate"
    grdCur.TextMatrix(0, 4) = "Begin Date"
    grdCur.TextMatrix(0, 5) = "Sage Code"
    
End Sub


Private Sub grdCur_DblClick()

   Call navigate_grdCurr
    
End Sub



Private Sub grdCur_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call navigate_grdCurr
    End If
End Sub
Private Sub optmnu_Click(Index As Integer)
Dim txtSQL$
Dim inTxt$
Dim i   As Integer
Dim j   As Integer
Dim m   As VbMsgBoxResult
Dim cib As New clsInputBox

    Select Case Index
        Case 0:     'Add
            gMODIFY = False 'iv
            If Len(grdCur.TextMatrix(1, 0)) > 0 Then
                grdCur.Rows = grdCur.Rows + 1
            End If
            j = grdCur.Rows
            grdCur.row = j - 1
            grdCur.TextMatrix(grdCur.row, 0) = txtNew(0).Tag

        Case 1:     'Remove
            gMODIFY = False
            If MsgBox("Are you sure to delete " & grdCur.TextMatrix(grdCur.row, 1) & "-" & grdCur.TextMatrix(grdCur.row, 2) & " Exchage: " & grdCur.TextMatrix(grdCur.row, 3) & " For Base " & grdCur.TextMatrix(grdCur.row, 0) & "", vbYesNo, GetAppTitle) = vbYes Then
                If grdCur.row > 1 Then
                    grdCur.RemoveItem (grdCur.row)
                Else
                    For i = 0 To grdCur.Cols - 1
                        grdCur.TextMatrix(1, i) = ""
                        grdCur.RowData(1) = 0
                    Next i
                End If
            Else
                Exit Sub
            End If
            
    Case 3:     'Set Value
        Select Case grdCur.col
        Case 1:     'Currency Code
            With cib
                .BoxCaption = "Currency Code"
                .BoxPromptText = "Enter the Currency Code:"
                .BoxDataType = ibxText
                .ShowDataTypeDescription = False
                .InputBoxValue "", inTxt$, m
            End With
        Case 4:     'Date
            inTxt$ = fGetDate("Select a Date", " & now & ")
        Case 5:     ' Sage Code
            With cib
                .BoxCaption = "Currency Code"
                .BoxPromptText = "Enter the Sage Code:"
                .BoxDataType = ibxText
                .ShowDataTypeDescription = False
                .InputBoxValue "", inTxt$, m
            End With
        End Select
        
    End Select
        
End Sub
Private Sub loadCurr()
Dim txtSQL$
Dim rcds&

    txtSQL$ = "SELECT base_currency, currency_code, description, exchange, currency_type, curr_start_date, SageCode  FROM curr"
    txtSQL$ = txtSQL$ & " WHERE base_currency ='" & Trim$(txtNew(0).Text) & "' AND currency_type = " & cmbType.ListIndex + 1 & " "
    txtSQL$ = txtSQL$ & " AND base_currency <> currency_code"
    txtSQL$ = txtSQL$ & " ORDER BY description"
    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
    If rcds& <= 0 Then
       Exit Sub
    Else
        RECSET(0).MoveFirst
        grdCur.clear
        grdCur.Rows = rcds& + grdCur.FixedRows
        grdCur.row = 0
        grdCur.row = 0
        grdCur.TextMatrix(0, 0) = "BaseCode"
        grdCur.TextMatrix(0, 1) = "ForeignCode"
        grdCur.TextMatrix(0, 2) = "Description"
        grdCur.TextMatrix(0, 3) = "ExchangeRate"
        grdCur.TextMatrix(0, 4) = "BeginDate"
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
            grdCur.RowData(grdCur.row) = RECSET(0)("currency_type")
            grdCur.CellAlignment = flexAlignLeftCenter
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


Private Sub txtNew_LostFocus(Index As Integer)
Dim txtSQL$
    txtNew(0).Text = Trim$(UCase$(txtNew(0).Text))
    
    txtSQL$ = "SELECT DISTINCT description FROM curr WHERE currency_code = '" & Trim$(txtNew(0).Text) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
        txtNew(1).Text = RECSET(0)("description")
        txtNew(0).enabled = False
        txtNew(1).enabled = False
    Else
        txtNew(1).Text = ""
        txtNew(0).enabled = True
        txtNew(1).enabled = True
    End If
   
End Sub

Private Sub navigate_grdCurr()
Dim txtSQL$
Dim invTxt$
Dim m   As VbMsgBoxResult
Dim cib As New clsInputBox

    Select Case grdCur.col
    Case 0: 'base currency
    Case 1: 'currency_code
        With cib
            .BoxCaption = "Foreign Currency Code"
            .BoxPromptText = "Enter the Foreign Currency Code:"
            .BoxDataType = ibxText
            .ShowDataTypeDescription = False
            .InputBoxValue "", invTxt$, m
        End With
        If m <> vbCancel Then
            If Len(invTxt$) > 0 Then
                grdCur.TextMatrix(grdCur.row, 1) = UCase$(Trim$(invTxt$))
                txtSQL$ = "SELECT DISTINCT description, SageCode FROM curr WHERE currency_code = '" & grdCur.TextMatrix(grdCur.row, 1) & "' order by SageCode desc"
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    grdCur.TextMatrix(grdCur.row, 2) = RECSET(0)("description")
                    If RECSET(0)("SageCode") <> vbNull Then
                        grdCur.TextMatrix(grdCur.row, 5) = RECSET(0)("SageCode")
                    Else
                        grdCur.TextMatrix(grdCur.row, 5) = " "
                    End If
                End If
            End If
        End If
    Case 2: 'description
        If Len(Trim$(grdCur.TextMatrix(grdCur.row, 2))) <= 0 Then
            With cib
                .BoxCaption = "Currency Description"
                .BoxPromptText = "Enter the Currency Description"
                .BoxDataType = ibxText
                .ShowDataTypeDescription = False
                .InputBoxValue "", invTxt$, m
            End With
            'If m <> vbCancel Then Exit Sub
            grdCur.TextMatrix(grdCur.row, 2) = Trim$(invTxt$)
        End If
    Case 3: 'rate
        With cib
            .BoxCaption = "Foreign Exchange"
            .BoxPromptText = "Enter Exchange Rate:"
            .BoxDataType = ibxDouble
            .ShowDataTypeDescription = False
            .InputBoxValue grdCur.TextMatrix(grdCur.row, grdCur.col), invTxt$, m
        End With
        If m <> vbCancel Then
            If Val(invTxt$) > 0 Then
                grdCur.TextMatrix(grdCur.row, 3) = Trim$(invTxt$)
            End If
        End If
    Case 4: 'date
        invTxt$ = fGetDate("Select a Date", grdCur.TextMatrix(grdCur.row, grdCur.col))
        If IsDate(invTxt$) Then
            grdCur.TextMatrix(grdCur.row, 4) = Format(Trim$(invTxt$), gDateFmt)
        End If
    Case 5: ' Sage Code
        If Len(Trim$(grdCur.TextMatrix(grdCur.row, 5))) <= 0 Then
            With cib
                .BoxCaption = "Currency Description"
                .BoxPromptText = "Enter the Sage Code"
                .BoxDataType = ibxText
                .ShowDataTypeDescription = False
                .InputBoxValue "", invTxt$, m
            End With
            'If m <> vbCancel Then Exit Sub
            grdCur.TextMatrix(grdCur.row, 5) = Trim$(invTxt$)
        End If
    End Select
        
End Sub
