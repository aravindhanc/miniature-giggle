VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Begin VB.Form frmWait 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Wait List"
   ClientHeight    =   3780
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6165
   Icon            =   "frmWait.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3780
   ScaleWidth      =   6165
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdsav 
      Caption         =   "&Save"
      Height          =   375
      Left            =   3360
      TabIndex        =   2
      Top             =   3240
      Width           =   1095
   End
   Begin VB.CommandButton cmdaclose 
      Caption         =   "&Close"
      Height          =   375
      Left            =   4800
      TabIndex        =   3
      Top             =   3240
      Width           =   1215
   End
   Begin MSFlexGridLib.MSFlexGrid grdWait 
      Height          =   2775
      Left            =   120
      TabIndex        =   1
      Top             =   360
      Width           =   5895
      _ExtentX        =   10398
      _ExtentY        =   4895
      _Version        =   393216
      FixedCols       =   0
      RowHeightMin    =   315
      ForeColorFixed  =   10485760
      BackColorBkg    =   12632256
      AllowUserResizing=   1
   End
   Begin VB.Label Label1 
      Caption         =   "List of Available Wait List Items:"
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   4695
   End
End
Attribute VB_Name = "frmWait"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub LoadAllotGrd()
Dim txtSQL$
Dim i%, j%
Dim AvailRoom As Integer
Dim AvailStat As Boolean

    i = 0
    j = 0
    SetMousePointer vb6Hourglass
    'Getting Allotment Detail and Available Allotment Data
    txtSQL = "SELECT trip_id, detail_date, pool_code, pool_quantity, no_days FROM fit_trip_Detail_supplier WHERE pool_quantity=4  AND detail_date >='" & Format(Now, gDateFmt) & "' AND supplier_type NOT IN (0,9) AND LEN(pool_code)>0 AND pool_code NOT IN('FREESALE','ONREQUEST','MANUAL')  ORDER BY trip_id ASC"
    If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
         Do Until RECSET(0).EOF
            AvailRoom = 0
            j = 0
            txtSQL = "SELECT (current_allotment - allotment_sold) AS available, allotment_status FROM inventory_detail WHERE allotment_id='" & RECSET(0)("pool_code") & "' AND allotment_date >=' " & Format(RECSET(0)("detail_date"), gDateFmt) & "' AND allotment_date<'" & Format(RECSET(0)("detail_date") + RECSET(0)("no_days"), gDateFmt) & "'"
            If ATTEMPT(1, QUERY, txtSQL, False) > 0 Then
                Do Until RECSET(1).EOF
                     j = j + 1
                    If RECSET(1)("available") <= 0 Or RECSET(1)("allotment_status") = "C" Or RECSET(1)("allotment_status") = "R" Then
                       AvailStat = True
                       GoTo x:
                    Else
                       AvailStat = False
                       If j = 1 Then
                          AvailRoom = RECSET(1)("available")
                       ElseIf AvailRoom > RECSET(1)("available") Then
                          AvailRoom = RECSET(1)("available")
                       End If
                    End If
                    RECSET(1).MoveNext
                Loop
             End If
            
             If AvailStat = False Then
                grdWait.Rows = grdWait.Rows + 1
                i = grdWait.Rows - 1
                grdWait.TextMatrix(i, 0) = RECSET(0)("trip_id")
'kc                grdWait.TextMatrix(i, 1) = Format(RECSET(0)("detail_date"), gDateFmt)
'kc  Must have full detail_date in order to update item.
                grdWait.TextMatrix(i, 1) = RECSET(0)("detail_date")
                grdWait.TextMatrix(i, 2) = "" & RECSET(0)("pool_code")
                grdWait.RowData(i) = RECSET(0)("pool_quantity")
                Select Case RECSET(0)("pool_quantity")
                Case 0:
                    grdWait.TextMatrix(i, 4) = "R"
                Case 1:
                    grdWait.TextMatrix(i, 4) = "Cnf"
                Case 2:
                    grdWait.TextMatrix(i, 4) = "O"
                Case 3:
                    grdWait.TextMatrix(i, 4) = "X"
                Case 4:
                    grdWait.TextMatrix(i, 4) = "W/L"
                End Select
                grdWait.TextMatrix(i, 3) = AvailRoom
             End If
x:           RECSET(0).MoveNext
        Loop
    End If
    SetMousePointer vb6Default
    
End Sub

Private Sub cmdaclose_Click()
    Unload Me
End Sub

Private Sub cmdsav_Click()
 Dim txtSQL$, txtsql1$
 Dim pool%, i%, j%, k%
    For i = 1 To grdWait.Rows - 1
        If grdWait.TextMatrix(i, 4) = "Cnf" Then
                Select Case grdWait.TextMatrix(i, 4)
                    Case "R":
                      pool = 0
                    Case "Cnf":
                      pool = 1
                    Case "O":
                      pool = 2
                    Case "X":
                      pool = 3
                    Case "W/L":
                      pool = 4
                End Select
        'Update fit_trip_supplier
             txtSQL = "UPDATE fit_trip_detail_supplier SET pool_quantity=" & Val(pool) & " WHERE pool_code='" & grdWait.TextMatrix(i, 2) & "' AND  detail_date='" & grdWait.TextMatrix(i, 1) & "' AND pool_quantity=" & grdWait.RowData(i) & " AND trip_id=" & Val(grdWait.TextMatrix(i, 0))
             If ATTEMPT(0, TRANSACTION, txtSQL, False) < 0 Then
                 gDB.RollbackTrans
                 Exit Sub
             End If
        'Update Inventory_Detail
             txtSQL = "SELECT no_days  FROM fit_trip_detail_supplier WHERE pool_code='" & grdWait.TextMatrix(i, 2) & "' AND  detail_date='" & grdWait.TextMatrix(i, 1) & "'"
             If ATTEMPT(1, QUERY, txtSQL, False) > 0 Then
              For j = 0 To RECSET(1)("no_days") - 1
                txtSQL = "UPDATE inventory_detail SET allotment_sold=(" & "SELECT allotment_sold FROM inventory_detail WHERE allotment_id='" & grdWait.TextMatrix(i, 2) & "' AND  allotment_date='" & Format(CDate(grdWait.TextMatrix(i, 1)) + j, gDateFmt) & "'" & ") + 1  WHERE allotment_id='" & grdWait.TextMatrix(i, 2) & "' AND  allotment_date='" & Format(CDate(grdWait.TextMatrix(i, 1)) + j, gDateFmt) & "'"
                If ATTEMPT(0, TRANSACTION, txtSQL, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
              Next j
            End If
     End If
  Next i
  LoadAllotGrd
End Sub

Private Sub Form_Activate()

    grdWait.Rows = 2
    LoadAllotGrd
 
End Sub

Private Sub Form_Load()

    Call PositionForm(Me, Screen.ActiveForm, 500, 500)
    
    grdWait.Cols = 5
    grdWait.TextArray(0) = "Reservation #"
    grdWait.TextArray(1) = "Detail Date"
    grdWait.TextArray(2) = "Allotment"
    grdWait.TextArray(3) = "Available "
    grdWait.TextArray(4) = "Confirm"
    grdWait.ColWidth(1) = 1000
    grdWait.ColWidth(0) = 1200
    
End Sub

Private Sub grdWait_Click()
 Dim i%, j%
 Dim CheckArr(1) As String
 Dim dte As Byte, code As Byte
 
    If grdWait.col <> 4 Then Exit Sub
    
    If grdWait.TextMatrix(grdWait.Row, 4) = "W/L" And Val(grdWait.TextMatrix(grdWait.Row, 3)) <= 0 Then Exit Sub
    
    Select Case grdWait.TextMatrix(grdWait.Row, 4)
    Case "O":
        grdWait.TextMatrix(grdWait.Row, 4) = "A"
    Case "Cnf":
        grdWait.TextMatrix(grdWait.Row, 4) = "W/L"
    Case "R":
        grdWait.TextMatrix(grdWait.Row, 4) = "O"
    Case "W/L"
        grdWait.TextMatrix(grdWait.Row, 4) = "Cnf"
    Case "X":
        grdWait.TextMatrix(grdWait.Row, 4) = "R"
    End Select
        
    If grdWait.TextMatrix(grdWait.Row, 4) = "Cnf" Then   'Ckecking For Duplicate Allotment
        dte = 0: code = 0
        CheckArr(0) = grdWait.TextMatrix(grdWait.Row, 1)
        CheckArr(1) = grdWait.TextMatrix(grdWait.Row, 2)
        For i = 1 To grdWait.Rows - 1
            dte = 0: code = 0
            If i = grdWait.Row Then grdWait.TextMatrix(i, 3) = grdWait.TextMatrix(i, 3) - 1: GoTo y:
            If CheckArr(0) = grdWait.TextMatrix(i, 1) Then dte = 1
            If CheckArr(1) = grdWait.TextMatrix(i, 2) Then code = 1
            If dte = 1 And code = 1 Then grdWait.TextMatrix(i, 3) = grdWait.TextMatrix(i, 3) - 1
y:      Next i
     ElseIf grdWait.TextMatrix(grdWait.Row, 4) = "W/L" Then
        dte = 0: code = 0
        CheckArr(0) = grdWait.TextMatrix(grdWait.Row, 1)
        CheckArr(1) = grdWait.TextMatrix(grdWait.Row, 2)
        For i = 1 To grdWait.Rows - 1
           dte = 0: code = 0
           If i = grdWait.Row Then grdWait.TextMatrix(i, 3) = grdWait.TextMatrix(i, 3) + 1: GoTo d:
           If CheckArr(0) = grdWait.TextMatrix(i, 1) Then dte = 1
           If CheckArr(1) = grdWait.TextMatrix(i, 2) Then code = 1
           If dte = 1 And code = 1 Then grdWait.TextMatrix(i, 3) = grdWait.TextMatrix(i, 3) + 1
d:      Next i
    End If
    
End Sub

