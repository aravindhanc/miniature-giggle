VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAcctRecon 
   Caption         =   "Account Reconciliation"
   ClientHeight    =   5025
   ClientLeft      =   2055
   ClientTop       =   1275
   ClientWidth     =   6315
   LinkTopic       =   "Form1"
   ScaleHeight     =   5025
   ScaleWidth      =   6315
   Begin VB.ListBox lstCurrency 
      Height          =   1410
      Left            =   1920
      Style           =   1  'Checkbox
      TabIndex        =   11
      Top             =   2040
      Width           =   4215
   End
   Begin VB.ComboBox cmbOffice 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   1920
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   1080
      Width           =   3135
   End
   Begin VB.CommandButton cmd 
      Caption         =   "Create File"
      Height          =   375
      Index           =   0
      Left            =   840
      TabIndex        =   4
      Top             =   4440
      Width           =   1575
   End
   Begin VB.TextBox txtFileName 
      Height          =   315
      Left            =   1920
      MaxLength       =   20
      TabIndex        =   3
      Top             =   3840
      Width           =   3015
   End
   Begin VB.CommandButton cmd 
      Caption         =   "Exit"
      Height          =   375
      Index           =   1
      Left            =   4320
      TabIndex        =   5
      Top             =   4440
      Width           =   1335
   End
   Begin MSComCtl2.DTPicker dtPick 
      Height          =   300
      Index           =   0
      Left            =   1920
      TabIndex        =   1
      Top             =   1560
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   529
      _Version        =   393216
      CustomFormat    =   "d MMM yyyy"
      Format          =   57409539
      CurrentDate     =   36942
   End
   Begin MSComCtl2.DTPicker dtPick 
      Height          =   300
      Index           =   1
      Left            =   3600
      TabIndex        =   2
      Top             =   1560
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   529
      _Version        =   393216
      CustomFormat    =   "d MMM yyyy"
      Format          =   57409539
      CurrentDate     =   36942
   End
   Begin VB.Label Label6 
      Alignment       =   1  'Right Justify
      Caption         =   "Currency :"
      Height          =   255
      Index           =   2
      Left            =   960
      TabIndex        =   12
      Top             =   2040
      Width           =   735
   End
   Begin VB.Label Label1 
      Caption         =   "NOTE - This function only integrates with the Deskbank Account Reconciliation System (Westpac)"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404080&
      Height          =   615
      Left            =   240
      TabIndex        =   10
      Top             =   120
      Width           =   5775
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Office:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   1080
      TabIndex        =   9
      Top             =   1080
      Width           =   615
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "From/To Date:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   3
      Left            =   480
      TabIndex        =   8
      Top             =   1560
      Width           =   1215
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "File Name:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   4
      Left            =   1920
      TabIndex        =   7
      Top             =   3600
      Width           =   975
   End
   Begin VB.Label lblDir 
      AutoSize        =   -1  'True
      Caption         =   "c:\temp\"
      Height          =   195
      Left            =   1080
      TabIndex        =   6
      Top             =   3840
      Visible         =   0   'False
      Width           =   735
   End
End
Attribute VB_Name = "frmAcctRecon"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim GCOYCODE            As String   'Coy being processed
Dim txtSQL$
Dim rcds&

Private Type DetailRecord1

    RecType         As String * 1   'Record type - Always "1"
    ACCT            As String * 5   'The code (id) allocated for the Bank Account in the PC software
    Seg             As String * 5   'The segment code allocated in the PC software
    Ref             As String * 7   'Cheque#
    Date            As String * 8   'Must be in format DD/MM/YY
    Amt             As String * 10  'The transaction amount in dollars and cents
    Type            As String * 2   'DR/CR
    Cparty          As String * 1   'Counterparty Code which is optional. Leave blank
    Memo            As String * 35  'Payees Name
    RDelim          As String * 2   'CarriageReturn-LineFeed
    
End Type

Private Type DetailRecord2

    RecType         As String * 1   'Record type - Always "2"
    Ldg             As String * 19  'General Ledger Code
    LdgAmt          As String * 10  'The transaction amount in dollars and cents to be distributed to the general ledger code
    RDelim          As String * 2   'CarriageReturn-LineFeed
    
End Type

Private Sub CreateAcctRecFile()
    Dim fso As FileSystemObject
    Dim MyFile As File
    Dim MyTxtStream As TextStream
    Dim txtLine As String
    Dim currencies As String
    Dim i As Integer
    
    Dim oFile           As String
    Dim oChan           As Long
    Dim oFileOpen       As Boolean
    
    Dim detRec1         As DetailRecord1
    Dim detRec2         As DetailRecord2
    
    Dim txtDay As String
    Dim txtMonth As String
    Dim txtYear As String

    On Error GoTo CreateAcctRec_Err
    
    If cmbOffice.ListIndex < 0 Then
        Call MsgBox("Select an Office.", vbOKOnly, GetAppTitle)
        Exit Sub
    End If
    If lstCurrency.ListCount > 0 Then
        If lstCurrency.selCount <= 0 Then
            Call MsgBox("Select a currency(s).", vbExclamation, GetAppTitle)
            Exit Sub
        End If
    End If
    If Trim$(txtFileName.Text) = "" Then
        Call MsgBox("Enter a File Name.", vbOKOnly, GetAppTitle)
        Exit Sub
    End If
    
    'Determine currency selection criteria
    currencies = ""
    If lstCurrency.Selected(0) = False Then
        For i = 1 To lstCurrency.ListCount - 1
            If lstCurrency.Selected(i) = True Then
                If Len(currencies) = 0 Then
                    currencies = "'" & Trim(Left(lstCurrency.List(i), InStr(lstCurrency.List(i), "-") - 1)) & "'"
                Else
                    currencies = currencies & ", '" & Trim(Left(lstCurrency.List(i), InStr(lstCurrency.List(i), "-") - 1)) & "'"
                End If
            End If
        Next i
    End If
    
    'Retrieve transactions (exclude EFT transactions)
    txtSQL$ = "SELECT check_mco, transaction_date, sum(app_local) as app_local, name FROM transaction_find_view LEFT JOIN users ON transaction_find_view.creator_id = users.usr_id WHERE transaction_find_view.company_code = " & gCoID & " AND transaction_find_view.type = 'D' AND transaction_find_view.transaction_date BETWEEN '" & Format(dtPick(0).Value, gDateFmt) & "' AND '" & Format(dtPick(1).Value, gDateFmt) & "' AND Left(check_mco, 1) <> 'E'"
    If cmbOffice.ListIndex > 0 Then
        txtSQL$ = txtSQL$ & " AND users.office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex)
    End If
    If currencies <> "" Then
        txtSQL$ = txtSQL$ & " AND currency_code in (" & currencies & ")"
    End If
    txtSQL$ = txtSQL$ & " GROUP BY check_mco, transaction_date, name"
    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
    If rcds& > 0 Then
  
        'oFile = Trim$(lblDir) & Trim$(txtFileName.Text)
        oFile = Trim$(txtFileName.Text)
        If Len(Dir(oFile)) > 0 Then
            Kill oFile
        End If
        
        'Create file system object
        Set fso = New FileSystemObject
        
        'Create a text file
        Call fso.CreateTextFile(oFile, True)
        Set MyFile = fso.GetFile(oFile)
        
        'Create a text stream for read and write
        Set MyTxtStream = MyFile.OpenAsTextStream(ForWriting)
                    
        '=======    Write out the detail records
        
        Do Until RECSET(0).EOF
            
            '=======    Write out the TYPE 1 detail record
            txtLine = "1,"
            txtLine = txtLine & """00001""" & ","
            txtLine = txtLine & """00001""" & ","
            txtLine = txtLine & """" & Trim$(RECSET(0)("check_mco")) & """" & ","
            txtDay = CStr(day(RECSET(0)("transaction_date")))
            txtMonth = CStr(Month(RECSET(0)("transaction_date")))
            txtYear = Right$(CStr(Year(RECSET(0)("transaction_date"))), 2)
            
            txtLine = txtLine & """" & Format(txtDay, "00") & "/" & Format(txtMonth, "00") & "/" & txtYear & """" & ","
            txtLine = txtLine & CStr(Format(RECSET(0)("app_local"), "######.00")) & ","
            txtLine = txtLine & """Dr""" & ","
            txtLine = txtLine & """""" & ","
            txtLine = txtLine & """" & Trim$(RECSET(0)("name")) & """"
            MyTxtStream.WriteLine (txtLine)
            
            '=======    Write out the TYPE 2 detail record
            txtLine = "2,"
            txtLine = txtLine & """0000000001""" & ","
            txtLine = txtLine & CStr(Format(RECSET(0)("app_local"), "######.00"))
            MyTxtStream.WriteLine (txtLine)
            
            RECSET(0).MoveNext
            
        Loop
    
        MyTxtStream.Close
        Set fso = Nothing
        
        Call MsgBox("File has been created.", vbOKOnly, GetAppTitle)
        Exit Sub
        
    Else
        Call MsgBox("No Transactions Exist for this selection.", vbOKOnly, GetAppTitle)
        Exit Sub
    End If

    GoTo CreateAcctRec_End
    
CreateAcctRec_End:
    On Error Resume Next
    If oFileOpen Then
        oFileOpen = False
        Close #oChan
    End If
    Exit Sub
    
CreateAcctRec_Err:
    Ehandler Err.Number, Err.Description
    GoTo CreateAcctRec_End
    
End Sub

Private Sub cmd_Click(Index As Integer)
    
    Select Case Index
    Case 0: 'Create File
        Call CreateAcctRecFile
    Case 1: 'Exit
        Unload Me
        Exit Sub
    End Select

End Sub

Private Sub Form_Load()
    dtPick(0).Value = Format(Now, gDateFmt)
    dtPick(1).Value = Format(Now, gDateFmt)
    txtSQL$ = "SELECT office_id, office_name FROM office where company_code = " & gCoID & " ORDER BY office_name"
    Call LoadBox_wText(cmbOffice, txtSQL$, 0, vALL)
    
    txtSQL = "SELECT DISTINCT 0, currency_code + ' - ' + description FROM curr WHERE currency_type = 2 AND base_currency = '" & gCurr & "' ORDER by currency_code + ' - ' + description"
    Call LoadBox_wText(lstCurrency, txtSQL$, 0, vALL)
    lstCurrency.Selected(0) = True

End Sub

Private Sub lstCurrency_Click()
Dim i As Integer
    
    'Select/Deselect appropriate currencies within the list
    If lstCurrency.ListIndex = 0 Then
        For i = 1 To lstCurrency.ListCount - 1
            lstCurrency.Selected(i) = False
        Next i
    Else
        lstCurrency.Selected(0) = False
    End If
End Sub
