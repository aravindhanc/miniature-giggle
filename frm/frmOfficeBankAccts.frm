VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmOfficeBankAccts 
   Caption         =   "Office Bank Accounts"
   ClientHeight    =   3975
   ClientLeft      =   75
   ClientTop       =   405
   ClientWidth     =   9060
   LinkTopic       =   "Form1"
   ScaleHeight     =   3975
   ScaleWidth      =   9060
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSave 
      Caption         =   "Save"
      Height          =   375
      Left            =   4800
      TabIndex        =   7
      Top             =   3360
      Width           =   1095
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "Exit"
      Height          =   375
      Left            =   6720
      TabIndex        =   6
      Top             =   3360
      Width           =   1095
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "Delete"
      Height          =   375
      Left            =   8040
      TabIndex        =   5
      Top             =   1920
      Width           =   735
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "Add"
      Height          =   375
      Left            =   8040
      TabIndex        =   4
      Top             =   1320
      Width           =   735
   End
   Begin VB.TextBox txtOffice 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1440
      TabIndex        =   0
      Top             =   120
      Width           =   4665
   End
   Begin MSFlexGridLib.MSFlexGrid grdAccounts 
      Height          =   2415
      Left            =   120
      TabIndex        =   2
      Top             =   840
      Width           =   7695
      _ExtentX        =   13573
      _ExtentY        =   4260
      _Version        =   393216
      FocusRect       =   2
      AllowUserResizing=   1
   End
   Begin VB.TextBox txt 
      BorderStyle     =   0  'None
      Height          =   225
      Left            =   1200
      TabIndex        =   8
      Top             =   960
      Width           =   975
   End
   Begin VB.Label lbl 
      Caption         =   "List of Accounts:"
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   3
      Top             =   480
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Office Name:"
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   1095
   End
End
Attribute VB_Name = "frmOfficeBankAccts"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.
Dim Loading As Integer

Private Sub cmdAdd_Click()
    
    grdAccounts.Rows = grdAccounts.Rows + 1

End Sub

Private Sub cmdDelete_Click()
    grdAccounts.Row = grdAccounts.rowsel
    grdAccounts.col = 1
    If Len(Trim$(grdAccounts.Text)) < 1 Then Exit Sub
    If MsgBox("Are you sure you want to delete this account?", vbYesNo, GetAppTitle) = vbNo Then
        Exit Sub
    Else
        If grdAccounts.Rows = grdAccounts.FixedRows + 1 Then
            grdAccounts.Rows = grdAccounts.FixedRows + 2
        End If
    
        grdAccounts.RemoveItem (grdAccounts.Row)
        txt.ZOrder 1
    End If
End Sub

Private Sub cmdExit_Click()
    Unload Me
End Sub

Private Sub cmdSave_Click()
Dim txtSQL$
Dim i As Integer
    
    'Validate data
    For i = 1 To grdAccounts.Rows - 1
        grdAccounts.Row = i
        If Trim$(grdAccounts.TextMatrix(grdAccounts.Row, 1)) <> "" Then
            If Len(grdAccounts.TextMatrix(grdAccounts.Row, 1)) > 50 Then
                MsgBox "Description cannot exceed 50 characters.", vbOKOnly + vbCritical, GetAppTitle
                Exit Sub
            End If
            If Len(grdAccounts.TextMatrix(grdAccounts.Row, 2)) > 10 Or Not IsNumeric(grdAccounts.TextMatrix(grdAccounts.Row, 2)) Then
                MsgBox "BSB cannot exceed 10 characters and must be numeric.", vbOKOnly + vbCritical, GetAppTitle
                Exit Sub
            End If
            If Len(grdAccounts.TextMatrix(grdAccounts.Row, 3)) > 10 Or Not IsNumeric(grdAccounts.TextMatrix(grdAccounts.Row, 3)) Then
                MsgBox "Account# cannot exceed 10 characters and must be numeric.", vbOKOnly + vbCritical, GetAppTitle
                Exit Sub
            End If
            If Len(grdAccounts.TextMatrix(grdAccounts.Row, 4)) > 3 Then
                MsgBox "Currency Code cannot exceed 3 characters.", vbOKOnly + vbCritical, GetAppTitle
                Exit Sub
            End If
        End If
    Next i

    txtSQL$ = "DELETE FROM office_bank_accounts WHERE office_id = " & Val(frmOfficeBankAccts.Tag) & ""
    For i = 1 To grdAccounts.Rows - 1
        grdAccounts.Row = i
        If (Trim$(grdAccounts.TextMatrix(grdAccounts.Row, 1)) <> "") And (Trim$(grdAccounts.TextMatrix(grdAccounts.Row, 2)) <> "") And (Trim$(grdAccounts.TextMatrix(grdAccounts.Row, 3)) <> "") And (Trim$(grdAccounts.TextMatrix(grdAccounts.Row, 4)) <> "") Then
            txtSQL$ = txtSQL$ & "; INSERT INTO office_bank_accounts (office_id, acc_id, acc_description, acc_bsb, acc_number, acc_currency)"
            txtSQL$ = txtSQL$ & " VALUES (" & Val(frmOfficeBankAccts.Tag) & "," & i & ",'" & grdAccounts.TextMatrix(grdAccounts.Row, 1) & "', '" & grdAccounts.TextMatrix(grdAccounts.Row, 2) & "', '" & grdAccounts.TextMatrix(grdAccounts.Row, 3) & "', '" & grdAccounts.TextMatrix(grdAccounts.Row, 4) & "')"
        End If
    Next i
    If ATTEMPT(0, TRANSACTION, txtSQL$, True) < 0 Then
        MsgBox "Data was not saved!", vbOKOnly + vbCritical, GetAppTitle
        Exit Sub
    End If
    MsgBox "You data has been successfully saved", vbOKOnly, GetAppTitle
End Sub

Private Sub Form_Load()
Dim txtSQL$
    frmOfficeBankAccts.Tag = Val(frmAddOffice!txtItem(0).Text)
    txtOffice.Text = frmAddOffice!txtItem(1).Text
        
    Call CLEARGrid(frmOfficeBankAccts.grdAccounts, "Description" & vbTab & "BSB" & vbTab & "Account#" & vbTab & "Currency")
    
    'Set column widths
    frmOfficeBankAccts.grdAccounts.Cols = 5
    frmOfficeBankAccts.grdAccounts.ColWidth(0) = 0       'nothing
    frmOfficeBankAccts.grdAccounts.ColWidth(1) = 3500     'Account Description
    frmOfficeBankAccts.grdAccounts.ColWidth(2) = 1000     'BSB
    frmOfficeBankAccts.grdAccounts.ColWidth(3) = 1500     'Account#
    frmOfficeBankAccts.grdAccounts.ColWidth(4) = 1000     'Currency

    'Load account details
    txtSQL$ = "SELECT 0, acc_description, acc_bsb, acc_number, acc_currency FROM office_bank_accounts WHERE office_id = " & Val(frmOfficeBankAccts.Tag) & " ORDER BY acc_description"
    Call LoadGrid(frmOfficeBankAccts.grdAccounts, txtSQL$, "Description" & vbTab & "BSB" & vbTab & "Account#" & vbTab & "Currency")

    'display first row
    frmOfficeBankAccts.grdAccounts.TopRow = 1

    'make first data cell the active cell
    frmOfficeBankAccts.grdAccounts.Row = 1
    frmOfficeBankAccts.grdAccounts.col = 1

End Sub

Private Sub grdAccounts_Click()
    'Place enterable text box into correct grid position
    If grdAccounts.Row > 0 And (grdAccounts.col = 1 Or grdAccounts.col = 2 Or grdAccounts.col = 3 Or grdAccounts.col = 4) Then
        txt.Left = grdAccounts.CellLeft + grdAccounts.Left
        txt.height = grdAccounts.cellheight
        txt.Top = grdAccounts.CellTop + grdAccounts.Top
        txt.width = grdAccounts.cellwidth
        txt.Text = grdAccounts.Text
        txt.ZOrder 0
        txt.SetFocus
    End If
End Sub

Private Sub txt_Change()
Dim i As Integer

    'Set selected grid cell with value from text box
    If grdAccounts.rowsel > 0 And grdAccounts.ColSel > 0 Then
        For i = grdAccounts.Row To grdAccounts.rowsel
            grdAccounts.TextMatrix(i, grdAccounts.col) = txt.Text
        Next i
    End If
End Sub

Private Sub txt_GotFocus()
    txt.SelStart = 0
    txt.SelLength = Len(txt.Text)
End Sub

Private Sub txt_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyLeft Then
        If grdAccounts.col > grdAccounts.FixedCols Then
            grdAccounts.col = grdAccounts.col - 1
        End If
    ElseIf KeyCode = vbKeyRight Then
        If grdAccounts.col < grdAccounts.Cols - 1 Then
            grdAccounts.col = grdAccounts.col + 1
        End If
    ElseIf KeyCode = vbKeyDown Then
        If grdAccounts.Row < grdAccounts.Rows - 1 Then
            grdAccounts.Row = grdAccounts.Row + 1
        End If
    ElseIf KeyCode = vbKeyUp Then
        If grdAccounts.Row > grdAccounts.FixedRows Then
            grdAccounts.Row = grdAccounts.Row - 1
        End If
    End If
End Sub
