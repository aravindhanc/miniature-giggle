VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmEFTCheques 
   Caption         =   "Process EFT/Cheques"
   ClientHeight    =   7380
   ClientLeft      =   2280
   ClientTop       =   2205
   ClientWidth     =   10290
   LinkTopic       =   "Form1"
   ScaleHeight     =   7380
   ScaleWidth      =   10290
   Begin VB.CheckBox chkResInfo 
      Caption         =   "Show Res Info."
      Height          =   255
      Left            =   120
      TabIndex        =   13
      Top             =   4680
      Width           =   1575
   End
   Begin VB.Frame fme 
      Caption         =   "Selection Type :"
      Height          =   975
      Left            =   120
      TabIndex        =   24
      Top             =   6120
      Width           =   1695
      Begin VB.OptionButton opt 
         Caption         =   "Cheque"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   26
         Top             =   600
         Width           =   1095
      End
      Begin VB.OptionButton opt 
         Caption         =   "EFT"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   25
         Top             =   240
         Value           =   -1  'True
         Width           =   1095
      End
   End
   Begin VB.CommandButton cmdViewRemit 
      Caption         =   "View Remittances"
      Height          =   375
      Left            =   120
      TabIndex        =   12
      Top             =   4200
      Width           =   1680
   End
   Begin VB.CommandButton cmdEMailRemit 
      Caption         =   "Send Remittances"
      Height          =   375
      Left            =   120
      TabIndex        =   14
      Top             =   5160
      Width           =   1680
   End
   Begin VB.ListBox lstSuppCust 
      Height          =   2760
      Left            =   1920
      Style           =   1  'Checkbox
      TabIndex        =   16
      Top             =   4200
      Width           =   6375
   End
   Begin VB.CommandButton cmdInfo 
      Caption         =   "View Batch Info."
      Height          =   375
      Left            =   3600
      TabIndex        =   8
      Top             =   2880
      Width           =   1560
   End
   Begin VB.ComboBox cmbChqBankAcct 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   1920
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   1200
      Width           =   8295
   End
   Begin VB.CommandButton cmdFaxRemmit 
      Caption         =   "Fax Remittances"
      Enabled         =   0   'False
      Height          =   375
      Left            =   120
      TabIndex        =   15
      Top             =   5640
      Visible         =   0   'False
      Width           =   1680
   End
   Begin VB.CommandButton cmdCreateEFT 
      Caption         =   "Create EFT"
      Height          =   375
      Left            =   5280
      TabIndex        =   11
      Top             =   3480
      Width           =   1560
   End
   Begin VB.CommandButton cmdSaveEFT 
      Caption         =   "Save EFT File As..."
      Height          =   375
      Left            =   240
      TabIndex        =   6
      Top             =   1920
      Width           =   1575
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   240
      Top             =   120
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.TextBox txtFileName 
      Height          =   795
      Left            =   1920
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   7
      Top             =   1920
      Width           =   8175
   End
   Begin VB.ComboBox cmbOffice 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   1920
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   120
      Width           =   4455
   End
   Begin VB.ComboBox cmbBatch 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   1920
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   480
      Width           =   4455
   End
   Begin VB.TextBox txtChqNum 
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   1920
      MaxLength       =   6
      TabIndex        =   4
      Top             =   1560
      Width           =   1785
   End
   Begin VB.ComboBox cmbEFTBankAcct 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   1920
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   840
      Width           =   8295
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "P&rint Cheques"
      Height          =   375
      Left            =   3600
      TabIndex        =   10
      Top             =   3480
      Width           =   1560
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   8640
      TabIndex        =   17
      Top             =   6840
      Width           =   1200
   End
   Begin VB.CommandButton cmdPost 
      Caption         =   "Pos&t Transactions"
      Height          =   375
      Left            =   1920
      TabIndex        =   9
      Top             =   3480
      Width           =   1560
   End
   Begin MSComCtl2.DTPicker dtPick 
      Height          =   300
      Left            =   5280
      TabIndex        =   5
      Top             =   1560
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   529
      _Version        =   393216
      CustomFormat    =   "d MMM yyyy"
      Format          =   90308611
      CurrentDate     =   36942
   End
   Begin MSComCtl2.DTPicker DTBtchPick 
      Height          =   300
      Index           =   0
      Left            =   6960
      TabIndex        =   27
      Top             =   135
      Width           =   1395
      _ExtentX        =   2461
      _ExtentY        =   529
      _Version        =   393216
      Format          =   90308609
      CurrentDate     =   36804
   End
   Begin MSComCtl2.DTPicker DTBtchPick 
      Height          =   300
      Index           =   1
      Left            =   8880
      TabIndex        =   28
      Top             =   135
      Width           =   1395
      _ExtentX        =   2461
      _ExtentY        =   529
      _Version        =   393216
      Format          =   90308609
      CurrentDate     =   36804
   End
   Begin MSComCtl2.DTPicker dtRemitt 
      Height          =   300
      Left            =   8400
      TabIndex        =   31
      Top             =   4680
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   529
      _Version        =   393216
      CustomFormat    =   "d MMM yyyy"
      Format          =   90308611
      CurrentDate     =   36942
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Remittance Date:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   5
      Left            =   8400
      TabIndex        =   32
      Top             =   4320
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "F&rom:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   4
      Left            =   6360
      TabIndex        =   30
      Top             =   150
      Width           =   495
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "&To:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   8400
      TabIndex        =   29
      Top             =   150
      Width           =   375
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   120
      X2              =   10200
      Y1              =   4080
      Y2              =   4080
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      Caption         =   "Cheque Bank Account:"
      Height          =   255
      Left            =   120
      TabIndex        =   23
      Top             =   1230
      Width           =   1695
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
      Left            =   1200
      TabIndex        =   22
      Top             =   150
      Width           =   615
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Beg. Chq/Seq#:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   480
      TabIndex        =   21
      Top             =   1575
      Width           =   1335
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Batch#:"
      Height          =   255
      Left            =   1080
      TabIndex        =   20
      Top             =   510
      Width           =   735
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Release Date:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   3
      Left            =   4080
      TabIndex        =   19
      Top             =   1590
      Width           =   1095
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      Caption         =   "EFT Bank Account:"
      Height          =   255
      Left            =   240
      TabIndex        =   18
      Top             =   870
      Width           =   1575
   End
End
Attribute VB_Name = "frmEFTCheques"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' dc-mod #APP-290 2014-06-26 Refund remittance email needs to go to accounts email instead of reservations email.

Option Explicit ' Force variable declaration.

Dim Loading As Boolean

Dim GCOYCODE            As String   'Coy being processed
Dim txtSQL$
Dim rcds&

Private Type EFTHeaderRecord_AUS

    RecType         As String * 1   'Record type - Always "0"
    Blank1          As String * 17  'Always blank filled
    ReelNum         As String * 2   'Always "01"
    FinName         As String * 3   'Approved financial institution abbreviation
    Blank2          As String * 7   'Always blank filled
    UserShortName   As String * 26  'User preferred name
    UserNumber      As String * 6   'User ID from Bank
    FileContents    As String * 12  'Description of file contents
    ProcessDate     As String * 6   'Date transactions can be released
    Blank3          As String * 40  'Always blank filled
    RDelim          As String * 2   'CarriageReturn-LineFeed
    
End Type

Private Type EFTDetailRecord_AUS

    RecType         As String * 1   'Record type - Always "1"
    bsbNum          As String * 7   'BSB Number
    acctNum         As String * 9   'Account number
    RecInd          As String * 1   'Always blank
    TransCode       As String * 2   'Valid industry trans code, in this case "50"
    TransAmt        As String * 10  'Amount
    AcctTitle       As String * 32  'Account title
    LodgRef         As String * 18  'Reference - appears on bank statement
    RemBSB          As String * 7   'Remitter BSB Number
    RemAcctNum      As String * 9   'Remitter Bank Account number
    RemName         As String * 16  'Remitter Name
    WTax            As String * 8   'Withholding tax
    RDelim          As String * 2   'CarriageReturn-LineFeed
    
End Type
Private Type EFTTotalRecord_AUS

    RecType         As String * 1   'Record type - Always 7
    bsbNum          As String * 7   'BSB Number
    Blank1          As String * 12  'Always blank
    NetTotal        As String * 10  'File (user) net total amount
    CreditTotal     As String * 10  'File (user) Credit total amount
    DebitTotal      As String * 10  'File (user) Debit total amount
    Blank2          As String * 24  'Always blank
    RecCount        As String * 6   'Number of type "1" records
    Blank3          As String * 40  'Always Blank
    RDelim          As String * 2   'CarriageReturn-LineFeed
    
End Type

Const eftRLen_AUS               As Long = 122

'=========NZ Record format

Private Type EFTHeaderRecord_NZ
    RecType                 As String * 1
    Reserved1               As String * 1
    Bank                    As String * 2
    Branch                  As String * 4
    Reserved2               As String * 2
    Reserved3               As String * 4
    Reserved4               As String * 6
    ProcessDate             As String * 8
    BankName                As String * 120
    UserID                  As String * 6
    Reserved5               As String * 6
    RDelim                  As String * 2
End Type

Private Type EFTDetailRecord_NZ
    RecType                 As String * 1
    Reserved1               As String * 1
    Bank                    As String * 2
    Branch                  As String * 4
    Account                 As String * 8
    Suffix                  As String * 4
    TrxCode                 As String * 2
    Reserved2               As String * 4
    Amount                  As String * 11
    InputSource             As String * 2
    DatabankCentre          As String * 2
    OrigBank                As String * 2
    OrigBranch              As String * 4
    BatchNum                As String * 4
    ThisPartyName           As String * 20
    ThisPartyRef            As String * 12
    ThisPartyPartic         As String * 12
    ThisPartyAnal           As String * 12
    OtherPartyName          As String * 20
    Reserved3               As String * 1
    OtherPartAccountNo      As String * 18
    Reserved4               As String * 1
    DueDate                 As String * 8
    Reserved5               As String * 3
    Reserved6               As String * 2
    RDelim                  As String * 2
End Type

Private Type EFTSettlementRecord_NZ
    RecordType              As String * 1
    ThisBank                As String * 2
    OtherBank               As String * 2
    Reserved1               As String * 14
    TotCRFrom               As String * 15
    TotDRFrom               As String * 15
    NetValue                As String * 15
    ValueSign               As String * 1
    Reserved2               As String * 93
    Reserved3               As String * 2
    RDelim                  As String * 2
End Type

Private Type EFTTrailerRecord_NZ
    RecType                 As String * 1
    TrxCount                As String * 6
    HashTotal               As String * 7
    Reserved1               As String * 6
    TotCR                   As String * 15
    TotDR                   As String * 15
    NetValue                As String * 15
    NetValueSign            As String * 1
    GrandTotal              As String * 15
    NetSettlement           As String * 15
    NetSettlementSign       As String * 1
    Reserved2               As String * 61
    Reserved3               As String * 2
    RDelim                  As String * 2
End Type

Const eftRLen_NZ                As Long = 162

' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long
'
'=====================================================

Private Sub CreateEFT_AUS()

    Dim oFile           As String
    Dim oChan           As Long
    Dim oFileOpen       As Boolean
    
    Dim coySet          As Recordset
    Dim coySetOpen      As Boolean
    Dim remSet          As Recordset
    Dim remSetOpen      As Boolean
    
    Dim hdrRec          As EFTHeaderRecord_AUS      'User defined record types
    Dim detRec          As EFTDetailRecord_AUS
    Dim totRec          As EFTTotalRecord_AUS
    
    Dim coyBSB          As String
    Dim coyAcct         As String
    Dim coyUserNum      As String
    Dim coyUserName     As String
    Dim CoyBankAbbrev   As String
    
    Dim filTot          As Long
    Dim drTot           As Long
    Dim crTot           As Long
    Dim nRecs           As Long
    Dim bpos            As Long
    Dim i               As Long
    Dim tmpC            As Currency
    Dim tamt            As Long
    
    Dim tmpS            As String
    
'=====================================================================================

    On Error GoTo CreateEFT_Err
    
    oFileOpen = False
    coySetOpen = False
    remSetOpen = False
    
    filTot = 0      'Amounts are all shown in cents we shift the position
    drTot = 0
    crTot = 0
    nRecs = 0
    
    'Retrieve bank details for the selected office
    txtSQL$ = "SELECT coyBankBSB, coyBankAcctNum, coyEFTPOSUserNumber, coyEFTPOSShortName, coyBankAbbrev FROM dbo.eft_bank_accounts (nolock) WHERE coyOfficeID = " & cmbEFTBankAcct.ItemData(cmbEFTBankAcct.ListIndex)
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        coyBSB = FormatBSB(RECSET(0)("coyBankBSB"))
        coyAcct = FormatAcct(RECSET(0)("coyBankAcctNum"))
        coyUserNum = RECSET(0)("coyEFTPOSUserNumber")
        coyUserName = RECSET(0)("coyEFTPOSShortName")
        CoyBankAbbrev = RECSET(0)("coyBankAbbrev")
    Else
        Call MsgBox("No Bank Details exist for this Office.", vbOKOnly, GetAppTitle)
        Exit Sub
    End If
   
    'Retrieve the transactions in the selected batch to be paid via EFT
    txtSQL$ = "SELECT company_code, batch_no, paymethod, bankaccttitle, bankbsb, bankacctnum, sum(net) as net, check_no, sup_cust_id , supplier_customer FROM dbo.disbursement_view1 (nolock) WHERE company_code = " & gCoID & " AND batch_no = " & cmbBatch.ItemData(cmbBatch.ListIndex) & " AND paymethod = 'E' GROUP BY batch_no, company_code, paymethod, bankaccttitle, bankbsb, bankacctnum, check_no, sup_cust_id, supplier_customer"
    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
    If rcds& > 0 Then
  
        oFile = Trim(txtFileName.Text)
        If Len(Dir(oFile)) > 0 Then
            Kill oFile
        End If
        
        oChan = FreeFile()
        Open oFile For Binary As #oChan
        oFileOpen = True
        bpos = 1
        
        '=======    Write out the header record
        
        hdrRec.RecType = "0"
        hdrRec.Blank1 = " "
        hdrRec.Blank2 = " "
        hdrRec.Blank3 = " "
        hdrRec.ReelNum = "01"
        hdrRec.FinName = CoyBankAbbrev
        hdrRec.UserShortName = coyUserName
        hdrRec.UserNumber = coyUserNum
        hdrRec.FileContents = "EFT Payments"
        hdrRec.ProcessDate = Format(dtPick.Value, "ddmmyy")
        hdrRec.RDelim = vbCrLf
        
        Put #oChan, bpos, hdrRec
        bpos = bpos + eftRLen_AUS
            
        '=======    Write out the detail records
        
        Do Until RECSET(0).EOF
            
            detRec.RecType = "1"
            detRec.bsbNum = FormatBSB(RECSET(0)("bankBSB"))
            detRec.acctNum = FormatAcct(RECSET(0)("bankAcctNum"))
            detRec.RecInd = " "
            detRec.TransCode = "50"
            tamt = CLng(RECSET(0)("net") * 100)
            detRec.TransAmt = Format(tamt, "0000000000")
            crTot = crTot + tamt
            detRec.AcctTitle = Trim$(RECSET(0)("bankAcctTitle"))
            detRec.LodgRef = "EFT#-" & Trim(RECSET(0)("check_no"))
            detRec.RemBSB = coyBSB
            detRec.RemAcctNum = coyAcct
            detRec.RemName = coyUserName
            detRec.WTax = "00000000"
            detRec.RDelim = vbCrLf
            
            Put #oChan, bpos, detRec
            bpos = bpos + eftRLen_AUS
            nRecs = nRecs + 1
            
            RECSET(0).MoveNext
            
        Loop
    
        '=======    Write out the Total Record

        filTot = crTot - drTot
        drTot = crTot
        totRec.RecType = "7"
        totRec.bsbNum = "999-999"           'Total record requires this BSB Number
        totRec.Blank1 = " "
        totRec.NetTotal = Format(filTot, "0000000000")
        totRec.CreditTotal = Format(crTot, "0000000000")
        totRec.DebitTotal = Format(0, "0000000000")
        totRec.Blank2 = " "
        totRec.RecCount = Format(nRecs, "000000")
        totRec.Blank3 = " "
        totRec.RDelim = vbCrLf
        
        Put #oChan, bpos, totRec
        
        Close #oChan
        oFileOpen = False
        
        tmpC = CCur(CDbl(crTot) / 100#)
        tmpS = "Completed." & vbCrLf & vbCrLf
        tmpS = tmpS & "Number of EFT Payment records = " & nRecs
        tmpS = tmpS & "   Run Total = " & Format(tmpC, "Currency")
        MsgBox tmpS, , "End of Job"
        
    Else
        Call MsgBox("No Transactions Exist for Processing in this batch.", vbOKOnly, GetAppTitle)
        Exit Sub
    End If

    GoTo CreateEFT_End
    
CreateEFT_End:
    On Error Resume Next
    If oFileOpen Then
        oFileOpen = False
        Close #oChan
    End If
    Exit Sub
    
CreateEFT_Err:
    MsgBox "Error: " & Err.Number & vbCrLf & vbCrLf & Err.Description, , "FATAL ERROR"
    GoTo CreateEFT_End
    
End Sub
Private Sub CreateEFT_NZ()

    Dim oFile           As String
    Dim oChan           As Long
    Dim oFileOpen       As Boolean
    
    Dim coySet          As Recordset
    Dim coySetOpen      As Boolean
    Dim remSet          As Recordset
    Dim remSetOpen      As Boolean
    
    Dim hdrRec          As EFTHeaderRecord_NZ
    Dim detRec          As EFTDetailRecord_NZ
    Dim setRec          As EFTSettlementRecord_NZ
    Dim totRec          As EFTTrailerRecord_NZ
    
    Dim coyBSB          As String
    Dim coyAcct         As String
    Dim coyUserNum      As String
    Dim coyUserName     As String
    Dim CoyBankAbbrev   As String
    Dim vAcct           As String
    
    Dim filTot          As Long
    Dim drTot           As Long
    Dim crTot           As Long
    Dim nRecs           As Long
    Dim bpos            As Long
    Dim i               As Long
    Dim tmpC            As Currency
    Dim tamt            As Long
    Dim hashTot         As Double
    Dim hashX           As String
    
    Dim tmpS            As String
    
    Dim b               As Long
    'Dim a               As Long
    Dim a               As Double
    Dim bx              As String
    Dim ax              As String
    Dim nzCoyAcct       As String
    
    Dim nzAcctNum       As String
    Dim nzBSB           As String * 6
    Dim nzAcctMain      As String * 8
    Dim nzAcctSuffix    As String * 4
    
    Const maxBanks                  As Long = 100
    Dim bankUsed(0 To maxBanks - 1) As Boolean
    Dim crBTot(0 To maxBanks - 1)   As Long
    Dim bkIdx                       As Long
    
'=====================================================================================

    On Error GoTo CreateEFT_Err
    
    oFileOpen = False
    
    filTot = 0      'Amounts are all shown in cents we shift the position
    drTot = 0
    crTot = 0
    nRecs = 0
    For i = 0 To maxBanks - 1
        bankUsed(i) = False
        crBTot(i) = 0
    Next i
    
    'Retrieve bank details for the selected office
    txtSQL$ = "SELECT coyBankBSB, coyBankAcctNum, coyEFTPOSUserNumber, coyEFTPOSShortName, coyBankAbbrev FROM dbo.eft_bank_accounts (nolock) WHERE coyOfficeID = " & cmbEFTBankAcct.ItemData(cmbEFTBankAcct.ListIndex)
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        coyBSB = RECSET(0)("coyBankBSB")
        coyAcct = RECSET(0)("coyBankAcctNum")
        coyUserNum = RECSET(0)("coyEFTPOSUserNumber")
        coyUserName = RECSET(0)("coyEFTPOSShortName")
        CoyBankAbbrev = RECSET(0)("coyBankAbbrev")
    Else
        Call MsgBox("No Bank Details exist for this Office.", vbOKOnly, GetAppTitle)
        Exit Sub
    End If
    
    'Retrieve the transactions in the selected batch to be paid via EFT
    txtSQL$ = "SELECT company_code, batch_no, paymethod, bankaccttitle, bankbsb, bankacctnum, sum(net) as net, check_no, sup_cust_id , supplier_customer FROM dbo.disbursement_view1 (nolock) WHERE company_code = " & gCoID & " AND batch_no = " & cmbBatch.ItemData(cmbBatch.ListIndex) & " AND paymethod = 'E' GROUP BY batch_no, company_code, paymethod, bankaccttitle, bankbsb, bankacctnum, check_no, sup_cust_id, supplier_customer"
    
    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
    If rcds& > 0 Then
    
'========   Format the NZ account format string

        b = coyBSB
        a = coyAcct
        bx = Format(b, "000000")
        ax = Format(a, "00000000")
        nzCoyAcct = bx & ax & "0000"
        
        oFile = Trim(txtFileName.Text)
        If Len(Dir(oFile)) > 0 Then
            Kill oFile
        End If
        
        oChan = FreeFile()
        Open oFile For Binary As #oChan
        oFileOpen = True
        bpos = 1
        
    '=======    Write out the header record
        
        With hdrRec
            .RecType = "A"
            .Reserved1 = "0"
            .Bank = "03"
            .Branch = "0059"
            .Reserved2 = "00"
            .Reserved3 = "0000"
            .Reserved4 = "000000"
            .ProcessDate = Format(dtPick.Value, "DDMMYYYY")
            .BankName = "WESTPAC BANKING CORPORATION - INTERNATIONAL"
            .UserID = Format(Trim$(coyUserNum), "000000")
            .Reserved5 = "000000"
            .RDelim = vbCrLf
        End With
        Put #oChan, bpos, hdrRec
        bpos = bpos + eftRLen_NZ
        
    '=======    Write out the detail records
    
        hashTot = 0#
        crTot = 0
        
        Do Until RECSET(0).EOF
            With detRec
                .RecType = "D"
                .Reserved1 = "0"
                .TrxCode = "50"
                .Reserved2 = "0000"
                .InputSource = "DC"
                .DatabankCentre = "  "
                .OrigBank = "03"
                .OrigBranch = "0059"
                .BatchNum = "0601"
                .Reserved3 = Space(1)
                .Reserved4 = Space(1)
                .Reserved5 = "000"
                .Reserved6 = "00"
                .DueDate = Format(dtPick.Value, "DDMMYYYY")
                .RDelim = vbCrLf
                tamt = CLng(RECSET(0)("net") * 100#)
                crTot = crTot + tamt    'Add to credit total
                .Bank = Format(Left$(RECSET(0)("bankBSB"), 2), "00")
                bkIdx = CLng(.Bank)
                .Amount = Format(tamt, "00000000000")
                crBTot(bkIdx) = crBTot(bkIdx) + tamt
                bankUsed(bkIdx) = True
                .ThisPartyName = Trim$(RECSET(0)("bankAcctTitle"))
                .ThisPartyRef = "APT EFT"
                .ThisPartyPartic = "EFT#-" & Trim(RECSET(0)("check_no"))
                vAcct = Trim$(RECSET(0)("bankAcctNum"))
                nzAcctMain = Format(Left$(vAcct, 7), "00000000")
                nzAcctSuffix = Format(Right$(vAcct, 2), "0000")
                .Account = nzAcctMain
                hashTot = hashTot + CDbl(.Account)  'Build account hash total
                .Branch = Format(Right$(RECSET(0)("bankBSB"), 4), "0000")
                .Suffix = nzAcctSuffix
                .ThisPartyAnal = "APTEFTDIRECT"
                .OtherPartyName = "AUST PACIFIC TOURING"
                .OtherPartAccountNo = nzCoyAcct
                .RDelim = vbCrLf
            End With
            
            Put #oChan, bpos, detRec
            bpos = bpos + eftRLen_NZ
            nRecs = nRecs + 1
            RECSET(0).MoveNext
            
        Loop
        
    '=======    Write out the Settlement Record for each bank
    
        For bkIdx = 0 To maxBanks - 1
            If bankUsed(bkIdx) Then
                With setRec
                    .RecordType = "S"
                    .ThisBank = Format(bkIdx, "00")
                    .OtherBank = "03"
                    .Reserved1 = String(14, "0")
                    tmpS = String(15, "0")
                    .TotCRFrom = Format(crBTot(bkIdx), tmpS)
                    .TotDRFrom = String(15, "0")
                    .NetValue = .TotCRFrom
                    .ValueSign = "C"
                    .Reserved2 = Space(93)
                    .Reserved3 = Space(2)
                    .RDelim = vbCrLf
                End With
                Put #oChan, bpos, setRec
                bpos = bpos + eftRLen_NZ
            End If
        Next bkIdx
        
    '=======    Write out the Total Record
    
        tmpS = String(10, "0")
        hashX = Format(hashTot, tmpS)
        
        With totRec
            .RecType = "T"
            .TrxCount = Format(nRecs, "000000")
            .HashTotal = Right$(hashX, 7)
            .Reserved1 = Space(6)
            tmpS = String(15, "0")
            .TotCR = Format(crTot, tmpS)
            .TotDR = String(15, "0")
            .NetValue = .TotCR
            .NetValueSign = "C"
            .GrandTotal = .TotCR
            .NetSettlement = .TotCR
            .NetSettlementSign = "C"
            .Reserved2 = Space(61)
            .Reserved3 = Space(2)
            .RDelim = vbCrLf
        End With
        
        Put #oChan, bpos, totRec
        bpos = bpos + eftRLen_NZ
        
        Close #oChan
        oFileOpen = False
        
        tmpC = CCur(CDbl(crTot) / 100#)
        tmpS = "Completed." & vbCrLf & vbCrLf & _
            "Number of EFT Payment records = " & nRecs & _
            vbCrLf & "Run Total = " & Format(tmpC, "Currency")
        For i = 0 To maxBanks - 1
            If bankUsed(i) Then
                tmpS = tmpS & vbCrLf & "  Bank " & Format(i, "00") & " = " & _
                    Format(CDbl(crBTot(i)) / 100, "Currency")
            End If
        Next i
        tmpS = tmpS & vbCrLf & vbCrLf & "File size (bytes)=" & bpos
        MsgBox tmpS, vbInformation, "End of Job"
    Else
        Call MsgBox("No Transactions Exist for Processing in this batch.", vbOKOnly, GetAppTitle)
        Exit Sub
    End If
    
    GoTo CreateEFT_End
    
CreateEFT_End:
    On Error Resume Next
    If oFileOpen Then
        oFileOpen = False
        Close #oChan
    End If
    
    Exit Sub
    
CreateEFT_Err:
    MsgBox "Error: " & Err.Number & vbCrLf & vbCrLf & Err.Description, , "FATAL ERROR"
    GoTo CreateEFT_End
    
End Sub
Private Function FormatBSB(anyBSB As String) As String

    Dim newBSB      As String * 7
    
    newBSB = Space(7)
    Mid$(newBSB, 1, 3) = Left$(anyBSB, 3)
    Mid$(newBSB, 4, 1) = "-"
    Mid$(newBSB, 5, 3) = Right$(anyBSB, 3)
    FormatBSB = newBSB
    
End Function
Private Function FormatAcct(anyAcct As String) As String

    Dim newAcct As String * 9
    Dim iDx     As Long
    Dim acLen   As Long
     
    newAcct = Space(9)
    acLen = CalcLen(Trim$(anyAcct))
    If acLen > 0 Then
        iDx = 10 - acLen
        Mid$(newAcct, iDx, acLen) = Trim$(anyAcct)
    End If
    
    FormatAcct = newAcct
    
End Function

Private Sub cmbOffice_Click()
    If cmbOffice.ListIndex > -1 Then
        'Load Batch(s) for the selected office
        txtSQL$ = "SELECT DISTINCT batch_no, CONVERT(varchar, batch_no) + ' - ' + creator_id + ' (' + ISNULL(convert(varchar(11), posted_date, 106), '') + ')' FROM disbursement WHERE company_code = " & gCoID & " AND office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " AND ((convert(datetime,  convert(varchar(11), posted_date, 106) ) >= '" & Format(DTBtchPick(0).Value, gDateFmt) & "' AND convert(datetime,  convert(varchar(11), posted_date, 106) ) <= CONVERT(datetime, '" & Format(DTBtchPick(1).Value, gDateFmt) & "')) OR (posted_date IS NULL)) ORDER BY batch_no DESC"
        Call LoadBox(cmbBatch, txtSQL, 0)
        
        'Load EFT Bank Accounts
        txtSQL$ = "SELECT coyOfficeID, coyName + ' - ' + coyBankName + ' (' + coyCurrency + ') ' + coyBankBSB + '/' + coyBankAcctNum FROM eft_bank_accounts ORDER BY coyName + ' - ' + coyBankName + ' (' + coyCurrency + ') ' + coyBankBSB + '/' + coyBankAcctNum"
        'Not required as APT Hampton does cheques/eft for other offices
        'WHERE CoyOfficeId = " & cmbOffice.ItemData(cmbOffice.ListIndex)
        Call LoadBox(cmbEFTBankAcct, txtSQL, 0)
        
        'Load Cheque Bank Accounts
        txtSQL$ = "SELECT coyOfficeID, coyName + ' - ' + coyChqBankName + ' (' + coyCurrency + ') ' + coyChqBankBSB + '/' + coyChqBankAcctNum FROM eft_bank_accounts ORDER BY coyName + ' - ' + coyChqBankName + ' (' + coyCurrency + ') ' + coyChqBankBSB + '/' + coyChqBankAcctNum"
        'Not required as APT Hampton does cheques/eft for other offices
        'WHERE CoyOfficeId = " & cmbOffice.ItemData(cmbOffice.ListIndex)
        Call LoadBox(cmbChqBankAcct, txtSQL, 0)
    End If
End Sub

Private Sub cmbBatch_Click()
Dim txtSQL$
Dim postChk As Boolean

    'If batch has already been posted then disable "post" button
    cmdPost.enabled = False
    txtChqNum.enabled = False
    If cmbBatch.ListIndex > -1 Then
        postChk = False
        txtSQL$ = "SELECT DISTINCT posted FROM disbursement WHERE company_code = " & gCoID & " AND batch_no = " & cmbBatch.ItemData(cmbBatch.ListIndex)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            If RECSET(0)("posted") = 0 Then
                cmdPost.enabled = True
                txtChqNum.enabled = True
            Else
                cmdPost.enabled = False
                txtChqNum.enabled = False
            End If
        End If
        
        'EFT
        If opt(0).Value = True Then
            txtSQL = "SELECT DISTINCT sup_cust_id, '(' + supplier_customer + ')' + name as name FROM disbursement_view1 WHERE office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " AND batch_no = " & cmbBatch.ItemData(cmbBatch.ListIndex) & " AND paymethod = 'E' ORDER BY name"
        Else    'Cheque
            txtSQL = "SELECT DISTINCT sup_cust_id, '(' + supplier_customer + ')' + name as name FROM disbursement_view1 WHERE office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " AND batch_no = " & cmbBatch.ItemData(cmbBatch.ListIndex) & " AND paymethod = 'C' ORDER BY name"
        End If
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Call LoadBox_wText(lstSuppCust, txtSQL, 0, vALL)
        End If
        
    End If
    
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub cmdCreateEFT_Click()
    If cmbOffice.ListIndex < 0 Then
        Call MsgBox("Select an Office.", vbOKOnly, GetAppTitle)
        Exit Sub
    End If
    If cmbBatch.ListIndex < 0 Then
        Call MsgBox("Select a Batch.", vbOKOnly, GetAppTitle)
        Exit Sub
    End If
    If cmbEFTBankAcct.ListIndex < 0 Then
        Call MsgBox("Select a Bank Account.", vbOKOnly, GetAppTitle)
        Exit Sub
    End If
    If Trim(txtFileName.Text) = "" Then
        Call MsgBox("Select an EFT file name.", vbOKOnly, GetAppTitle)
        Exit Sub
    End If
    
    Select Case cmbOffice.ItemData(cmbOffice.ListIndex)
    Case 1: 'APT Hampton (APT Australia)
        Call CreateEFT_AUS
    Case 7: 'APT Auckland (APT New Zealand)
        Call CreateEFT_NZ
    Case 20: 'All Ways Pacific Travel
        If cmbEFTBankAcct.ItemData(cmbEFTBankAcct.ListIndex) = 20 Then    'All-Ways Pacific UK (NZD)
            Call CreateEFT_NZ
        ElseIf cmbEFTBankAcct.ItemData(cmbEFTBankAcct.ListIndex) = 21 Then    'All-Ways Pacific UK (AUD)
            Call CreateEFT_AUS
        Else
            Call MsgBox("EFT is NOT AVAILABLE for this bank account", vbOKOnly)
            Exit Sub
        End If
    Case Else:
        Call MsgBox("EFT is NOT AVAILABLE for this office", vbOKOnly)
        Exit Sub
    End Select

End Sub

Private Sub cmdEMailRemit_Click()
Dim frmTxt$, txtSQL$, frmGrpTxt$
Dim rptName As String
Dim rptTitle As String
Dim param() As String
Dim sort() As String
Dim subfrmTxt() As String
Dim i As Integer
Dim sender As String
Dim emailAddr As String
Dim faxAddress As String
Dim messageText As String
Dim isTopDeck As Boolean
Dim supp_cust_type As String
Dim eNm As Long, eTXT As String
Dim attach As String
Dim arrAttach(0) As String
Dim subject As String

    If lstSuppCust.ListCount > 0 Then
        If lstSuppCust.ListIndex >= 0 Then
            If lstSuppCust.selCount <= 0 Then
                Call MsgBox("Select a customer(s)/supplier(s).", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        Else
            Call MsgBox("No Suppliers/Customers exist in this batch.", vbExclamation, GetAppTitle)
            Exit Sub
        End If

        If MsgBox("Are you sure you want to send these remittances?", vbYesNo, GetAppTitle) = vbNo Then Exit Sub
        
        subject = "APT Remittance"
        messageText = ""
        txtSQL$ = "SELECT fax_address, department_id FROM users LEFT JOIN office ON users.office_id = office.office_id WHERE usr_id = '" & FixQuote(gUSRID) & "'"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            faxAddress = RECSET(0)("fax_address")
            If RECSET(0)("department_id") = 57 Or RECSET(0)("department_id") = 59 Or RECSET(0)("department_id") = 61 Then
                isTopDeck = True
            Else
                isTopDeck = False
            End If
        End If
        'txtSQL$ = "SELECT internal_email FROM department WHERE department_id = " & gDeptID
        'If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        '    sender = RECSET(0)("internal_email")
        'Else
            'This has been hard coded due to insufficient licences for FaxMaker
            'Topdeck/Accounts
            If gDeptID = 60 Then
                sender = "accounts@topdeck.travel"
                subject = "Topdeck Remittance"
            Else
                sender = "accounts.receivable@aptouring.com.au" ' dc-mod #APP-290 "accpay@aptouring.com.au"
                subject = "APT Remittance"
            End If
        'End If
        For i = 1 To lstSuppCust.ListCount - 1
            supp_cust_type = ""
            emailAddr = ""
            If lstSuppCust.Selected(i) = True Or lstSuppCust.Selected(0) = True Then
                'Supplier
                If Left(lstSuppCust.List(i), 3) = "(S)" Then
                    frmTxt$ = "{disbursement_view1.company_code} = " & gCoID & " AND {disbursement_view1.batch_no} = " & cmbBatch.ItemData(cmbBatch.ListIndex) & " AND {disbursement_view1.supplier_customer} = 'S' AND {disbursement_view1.sup_cust_id} = " & lstSuppCust.ItemData(i)
                    'Retrieve suppliers email address
                    txtSQL$ = "SELECT case when isnull(accounts_email, '') = '' then accounts_fax else accounts_email end as accounts_email FROM supplier WHERE supplier_id = " & lstSuppCust.ItemData(i)
                    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                        If RECSET(0)("accounts_email") = "" Or vb6IsNull(RECSET(0)("accounts_email")) Then
                            emailAddr = ""
                        Else
                            emailAddr = Trim(RECSET(0)("accounts_email"))
                        End If
                    End If
                    supp_cust_type = "S"
                Else    'Customer
                    frmTxt$ = "{disbursement_view1.company_code} = " & gCoID & " AND {disbursement_view1.batch_no} = " & cmbBatch.ItemData(cmbBatch.ListIndex) & " AND {disbursement_view1.supplier_customer} = 'C' AND {disbursement_view1.sup_cust_id} = " & lstSuppCust.ItemData(i)
                    'Retrieve customer email address
                    ' dc-mod #APP-290
                    'txtSQL$ = "SELECT case when e_mail = '' then fax else e_mail end as e_mail FROM customer WHERE customer_id = " & lstSuppCust.ItemData(i)
                    txtSQL$ = "SELECT case when ISNULL(NULLIF(account_email, ''), e_mail) = '' then fax else ISNULL(NULLIF(account_email, ''), e_mail) end as e_mail FROM customer WHERE customer_id = " & lstSuppCust.ItemData(i)
                    ' end
                    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                        If RECSET(0)("e_mail") = "" Or vb6IsNull(RECSET(0)("e_mail")) Then
                            emailAddr = ""
                        Else
                            emailAddr = Trim(RECSET(0)("e_mail"))
                        End If
                    End If
                    supp_cust_type = "C"
                End If
                

                'EMAIL remittance advice
                If emailAddr <> "" Then
                    'Set the remitt date
                    txtSQL$ = "UPDATE disbursement SET remitt_date = '" & Format(dtRemitt.Value, gDateFmt) & " " & Format(time) & "' WHERE company_code = " & gCoID & " AND batch_no = " & cmbBatch.ItemData(cmbBatch.ListIndex) & " AND supplier_customer = '" & supp_cust_type & "' AND sup_cust_id = " & lstSuppCust.ItemData(i)
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                        MsgBox "Could not update remittance date. Contact Helpdesk", vbOKOnly, GetAppTitle
                        Exit Sub
                    End If
                    ReDim param(3)
                    param(1) = CStr(chkResInfo.Value)
                    param(2) = CStr(gOffID) 'cmbOffice.ItemData(cmbOffice.ListIndex)
                    param(3) = CStr(gDeptID)
                    ReDim sort(0)
                    ReDim subfrmTxt(0)
                    frmGrpTxt = ""
                    rptTitle = ""
                    rptName = gRPTDIR & "disbRemittance.rpt"
                    'Call SendReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt(), Trim(emailAddr), "APT Remittance", "", 2)
                    
                    '***********to be removed**********
                    
                                        
                    If IsNumeric(FixPhone(emailAddr)) Then
                        If Len(faxAddress) > 0 Then
                            messageText = Left(lstSuppCust.List(i), 30)
                            messageText = Right(messageText, Len(messageText) - 3)
                            If isTopDeck Then
                                messageText = "::p=low, c=topdeckcover" & vbCrLf & "::," & messageText & "," & Trim(emailAddr)
                            Else
                                messageText = "::p=low" & vbCrLf & "::," & messageText & "," & Trim(emailAddr)
                            End If
                            'emailAddr = "SMTP:" & Trim(faxAddress)
                            emailAddr = Trim(faxAddress)
                        Else
                            emailAddr = "[Fax:@" & Trim(FixPhone(emailAddr)) & "]"
                            messageText = "<~ref=" & Trim(lstSuppCust.List(i)) & ">" & vbCrLf & "<~sender=" & Trim(gUSRName) & ">"
                        End If
                    End If
                    
                    attach = "Remit" & Format(Now(), "dMMMyyyyhhmmss") & ".pdf"
                    Call SaveReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt(), "", subject, attach)
                    'Call MAPI_Fax(faxNumber, gEmail, "APT Remittance", Trim(messageText), gATTACHDIR & attach)
                    arrAttach(0) = gATTACHDIR & attach
                    Call EmailFile(25, "smtp_cheltenham", sender, emailAddr, "", subject, messageText, arrAttach(), eNm, eTXT)
                    Kill gATTACHDIR & attach
                Else
                    Call MsgBox("Remittance not sent for " & lstSuppCust.List(i) & ". Neither Email address nor Fax number set up!", vbExclamation, GetAppTitle)
                End If
            End If
        Next i
'        End If
    Else
        Call MsgBox("No Suppliers/Customers exist in this batch.", vbExclamation, GetAppTitle)
        Exit Sub
    End If
End Sub

Private Sub cmdFaxRemmit_Click()
'THIS PROCEDURE IS NOW REDUNDANT.
'Faxing and Email all through cmdEmailRemit
'Dim frmTxt$
'Dim txtSQL$
'Dim frmGrpTxt$
'Dim rptName             As String
'Dim rptTitle            As String
'Dim param()             As String
'Dim sort()              As String
'Dim subfrmTxt()         As String
'Dim i                   As Integer
'Dim faxNumber           As String
'Dim faxNumberTrunc      As String
'Dim messageText         As String
'Dim supp_cust_type      As String
'Dim faxAddress          As String
'Dim attach              As String
'Dim isTopDeck           As Boolean
'Dim eNm As Long, eTXT As String
'
'
'    If lstSuppCust.ListCount > 0 Then
'        If lstSuppCust.ListIndex >= 0 Then
'            If lstSuppCust.selCount <= 0 Then
'                Call MsgBox("Select a customer(s)/supplier(s).", vbExclamation, GetAppTitle)
'                Exit Sub
'            End If
'        Else
'            Call MsgBox("No Suppliers/Customers exist in this batch.", vbExclamation, GetAppTitle)
'            Exit Sub
'        End If
'
'        If MsgBox("Are you sure you want to FAX these remittances?", vbYesNo, GetAppTitle) = vbNo Then Exit Sub
'        faxAddress = ""
'        'pgh mod1860 - Add Topdeck Letterhead for Topdeck users
'        'txtSQL$ = "SELECT fax_address FROM office where office_id = " & gOffID
'        txtSQL$ = "SELECT fax_address, department_id FROM users LEFT JOIN office ON users.office_id = office.office_id WHERE usr_id = '" & FixQuote(gUSRID) & "'"
'        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
'            faxAddress = RECSET(0)("fax_address")
'            If RECSET(0)("department_id") = 57 Or RECSET(0)("department_id") = 59 Or RECSET(0)("department_id") = 61 Then
'                isTopDeck = True
'            Else
'                isTopDeck = False
'            End If
'        End If
'
'        MAPI_startSession
'
'        'All suppliers/customers selected
''        If lstSuppCust.Selected(0) = True Then
''            For i = 1 To lstSuppCust.ListCount - 1
''                supp_cust_type = ""
''                faxNumber = ""
''                'Supplier
''                If Left(lstSuppCust.List(i), 3) = "(S)" Then
''                    frmTxt$ = "{disbursement_view1.company_code} = " & gCoID & " AND {disbursement_view1.batch_no} = " & cmbBatch.ItemData(cmbBatch.ListIndex) & " AND {disbursement_view1.supplier_customer} = 'S' AND {disbursement_view1.sup_cust_id} = " & lstSuppCust.ItemData(i)
''                    'Retrieve suppliers fax#
''                    txtSQL$ = "SELECT accounts_fax FROM supplier WHERE supplier_id = " & lstSuppCust.ItemData(i)
''                    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
''                        If RECSET(0)("accounts_fax") = "" Or vb6IsNull(RECSET(0)("accounts_fax")) Then
''                            faxNumber = ""
''                            faxNumberTrunc = faxNumber
''                        Else
''                            faxNumber = "[Fax:@" & Trim(FixPhone(RECSET(0)("accounts_fax"))) & "]"
''                            faxNumberTrunc = Trim(FixPhone(RECSET(0)("accounts_fax")))
''                        End If
''                    End If
''                    supp_cust_type = "S"
''                Else    'Customer
''                    frmTxt$ = "{disbursement_view1.company_code} = " & gCoID & " AND {disbursement_view1.batch_no} = " & cmbBatch.ItemData(cmbBatch.ListIndex) & " AND {disbursement_view1.supplier_customer} = 'C' AND {disbursement_view1.sup_cust_id} = " & lstSuppCust.ItemData(i)
''                    'Retrieve customer fax#
''                    txtSQL$ = "SELECT fax FROM customer WHERE customer_id = " & lstSuppCust.ItemData(i)
''                    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
''                        If RECSET(0)("fax") = "" Or vb6IsNull(RECSET(0)("fax")) Then
''                            faxNumber = ""
''                            faxNumberTrunc = faxNumber
''                        Else
''                            faxNumber = "[Fax:@" & Trim(FixPhone(RECSET(0)("fax"))) & "]"
''                            faxNumberTrunc = Trim(FixPhone(RECSET(0)("fax")))
''                        End If
''                    End If
''                    supp_cust_type = "C"
''                End If
''                'FAX remittance advice
''                If faxNumber <> "" Then
''                    If Len(faxAddress) > 0 Then
''                        messageText = Left(lstSuppCust.List(i), 30)
''                        messageText = Right(messageText, Len(messageText) - 3)
''                        If isTopdeck Then
''                            messageText = "::p=low,c=topdeckcover" & vbCrLf & "::," & messageText & "," & faxNumberTrunc
''                        Else
''                            messageText = "::p=low" & vbCrLf & "::," & messageText & "," & faxNumberTrunc
''                        End If
''                        faxNumber = "SMTP:" & Trim(faxAddress)
''                    Else
''                        messageText = "<~ref=" & Trim(lstSuppCust.List(i)) & ">" & vbCrLf & "<~sender=" & Trim(gUSRName) & ">"
''                    End If
''                    'Set the remitt date
''                    txtSQL$ = "UPDATE disbursement SET remitt_date = '" & Format(dtRemitt.Value, gDateFmt) & " " & Format(time) & "' WHERE company_code = " & gCoID & " AND batch_no = " & cmbBatch.ItemData(cmbBatch.ListIndex) & " AND supplier_customer = '" & supp_cust_type & "' AND sup_cust_id = " & lstSuppCust.ItemData(i)
''                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
''                        MsgBox "Could not update remittance date. Contact Helpdesk", vbOKOnly, GetAppTitle
''                        Exit Sub
''                    End If
''                    ReDim param(3)
''                    param(1) = CStr(chkResInfo.Value)
''                    param(2) = CStr(gOffID) 'cmbOffice.ItemData(cmbOffice.ListIndex)
''                    param(3) = CStr(gDeptID)
''                    ReDim sort(0)
''                    ReDim subfrmTxt(0)
''                    frmGrpTxt = ""
''                    rptTitle = ""
''                    rptName = gRPTDIR & "disbRemittance.rpt"
''                    If Len(faxAddress) = 0 Then
''                        Call SendReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt(), Trim(faxNumber), "APT Remittance", Trim(messageText), 2)
''                    Else
''                        attach = "Remit" & Format(Now(), "dMMMyyyyhhmmss") & ".pdf"
''                        Call SaveReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt(), Trim(faxNumber), "APT Remittance", attach)
''                        Call MAPI_Fax(faxNumber, gEmail, "APT Remittance", Trim(messageText), gATTACHDIR & attach)
''                        Kill gATTACHDIR & attach
''                    End If
''                Else
''                    Call MsgBox("Remittance not sent for " & lstSuppCust.List(i) & ". Fax# not setup!", vbExclamation, GetAppTitle)
''                End If
''            Next i
''        Else
'            For i = 1 To lstSuppCust.ListCount - 1
'                supp_cust_type = ""
'                faxNumber = ""
'                If lstSuppCust.Selected(i) = True Or lstSuppCust.Selected(0) = True Then
'                    'Supplier
'                    If Left(lstSuppCust.List(i), 3) = "(S)" Then
'                        frmTxt$ = "{disbursement_view1.company_code} = " & gCoID & " AND {disbursement_view1.batch_no} = " & cmbBatch.ItemData(cmbBatch.ListIndex) & " AND {disbursement_view1.supplier_customer} = 'S' AND {disbursement_view1.sup_cust_id} = " & lstSuppCust.ItemData(i)
'                        'Retrieve suppliers fax#
'                        txtSQL$ = "SELECT accounts_fax FROM supplier WHERE supplier_id = " & lstSuppCust.ItemData(i)
'                        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
'                            If RECSET(0)("accounts_fax") = "" Or vb6IsNull(RECSET(0)("accounts_fax")) Then
'                                faxNumber = ""
'                                faxNumberTrunc = ""
'                            Else
'                                faxNumber = "[Fax:@" & Trim(FixPhone(RECSET(0)("accounts_fax"))) & "]"
'                                faxNumberTrunc = Trim(FixPhone(RECSET(0)("accounts_fax")))
'                            End If
'                        End If
'                        supp_cust_type = "S"
'                    Else    'Customer
'                        frmTxt$ = "{disbursement_view1.company_code} = " & gCoID & " AND {disbursement_view1.batch_no} = " & cmbBatch.ItemData(cmbBatch.ListIndex) & " AND {disbursement_view1.supplier_customer} = 'C' AND {disbursement_view1.sup_cust_id} = " & lstSuppCust.ItemData(i)
'                        'Retrieve customer fax#
'                        txtSQL$ = "SELECT fax FROM customer WHERE customer_id = " & lstSuppCust.ItemData(i)
'                        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
'                            If RECSET(0)("fax") = "" Or vb6IsNull(RECSET(0)("fax")) Then
'                                faxNumber = ""
'                                faxNumberTrunc = ""
'                            Else
'                                faxNumber = "[Fax:@" & Trim(FixPhone(RECSET(0)("fax"))) & "]"
'                                faxNumberTrunc = Trim(FixPhone(RECSET(0)("fax")))
'                            End If
'                        End If
'                        supp_cust_type = "C"
'                    End If
'                    'FAX remittance advice
'                    'messageText = "<~ref=" & Trim(lstSuppCust.List(I)) & ">" & vbCrLf & "<~sender=" & Trim(gUSRName) & ">"
'                    If faxNumber <> "" Then
'                        If Len(faxAddress) > 0 Then
'                            messageText = Left(lstSuppCust.List(i), 30)
'                            messageText = Right(messageText, Len(messageText) - 3)
'                            If isTopDeck Then
'                                messageText = "::p=low, c=topdeckcover" & vbCrLf & "::," & messageText & "," & faxNumberTrunc
'                            Else
'                                messageText = "::p=low" & vbCrLf & "::," & messageText & "," & faxNumberTrunc
'                            End If
'                            faxNumber = "SMTP:" & Trim(faxAddress)
'                        Else
'                            messageText = "<~ref=" & Trim(lstSuppCust.List(i)) & ">" & vbCrLf & "<~sender=" & Trim(gUSRName) & ">"
'                        End If
'                        'Set the remit date
'                        txtSQL$ = "UPDATE disbursement SET remitt_date = '" & Format(dtRemitt.Value, gDateFmt) & " " & Format(time) & "' WHERE company_code = " & gCoID & " AND batch_no = " & cmbBatch.ItemData(cmbBatch.ListIndex) & " AND supplier_customer = '" & supp_cust_type & "' AND sup_cust_id = " & lstSuppCust.ItemData(i)
'                        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
'                            MsgBox "Could not update remittance date. Contact Helpdesk", vbOKOnly, GetAppTitle
'                            Exit Sub
'                        End If
'                        ReDim param(3)
'                        param(1) = CStr(chkResInfo.Value)
'                        param(2) = CStr(gOffID) 'cmbOffice.ItemData(cmbOffice.ListIndex)
'                        param(3) = CStr(gDeptID)
'                        ReDim sort(0)
'                        ReDim subfrmTxt(0)
'                        frmGrpTxt = ""
'                        rptTitle = ""
'                        rptName = gRPTDIR & "disbRemittance.rpt"
'                        If Len(faxAddress) = 0 Then
'                            Call SendReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt(), Trim(faxNumber), "APT Remittance", Trim(messageText), 2)
'                        Else
'                            attach = "Remit" & Format(Now(), "dMMMyyyyhhmmss") & ".pdf"
'                            Call SaveReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt(), Trim(faxNumber), "APT Remittance", attach)
'                            Call MAPI_Fax(faxNumber, gEmail, "APT Remittance", Trim(messageText), gATTACHDIR & attach)
'                            Kill gATTACHDIR & attach
'                        End If
'
'
'                    Else
'                        Call MsgBox("Remittance not sent for " & lstSuppCust.List(i) & ". Fax# not setup!", vbExclamation, GetAppTitle)
'                    End If
'                End If
'            Next i
''        End If
'        MAPI_endSession
'    Else
'        Call MsgBox("No Suppliers/Customers exist in this batch.", vbExclamation, GetAppTitle)
'        Exit Sub
'    End If
'
End Sub

Private Sub cmdInfo_Click()
Dim frmTxt$, txtSQL$, frmGrpTxt$
Dim rptName As String
Dim rptTitle As String
Dim param() As String
Dim sort() As String
Dim subfrmTxt() As String
    
    If cmbOffice.ListIndex < 0 Then
        Call MsgBox("Select an Office.", vbOKOnly, GetAppTitle)
        Exit Sub
    End If
    
    If cmbBatch.ListIndex < 0 Then
        Call MsgBox("Select a Batch.", vbOKOnly, GetAppTitle)
        Exit Sub
    End If
    
    frmTxt$ = "{disbursement_view1.company_code} = " & gCoID & " AND {disbursement_view1.batch_no} = " & cmbBatch.ItemData(cmbBatch.ListIndex)
    ReDim param(0)
    ReDim sort(0)
    ReDim subfrmTxt(0)
    frmGrpTxt = ""
    rptTitle = "Disbursement Batch Information"
    rptName = gRPTDIR & "DisbBatchInfo.rpt"
    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())

End Sub

Private Sub cmdPost_Click()
Dim txtSQL$, supcust$, jnrl$, ACCT$, acct1$
Dim trans_no() As Long
Dim exchange As String
Dim PayMethod As String
Dim chqSeq As String
Dim StrChqSeq As String
Dim Name As String
Dim address1 As String
Dim address2 As String
Dim address3 As String
Dim address4 As String
Dim Last_Supplier_Customer As String
Dim Last_Sup_Cust_Id As Long
Dim i As Integer

    If cmbOffice.ListIndex < 0 Then
        Call MsgBox("Select an Office.", vbOKOnly, GetAppTitle)
        Exit Sub
    End If
    
    If cmbBatch.ListIndex < 0 Then
        Call MsgBox("Select a Batch.", vbOKOnly, GetAppTitle)
        Exit Sub
    End If

    'Validate Cheque/Sequence Number
    If Not IsNumeric(Trim(txtChqNum.Text)) Or Len(Trim(txtChqNum.Text)) <> 6 Then
        Call MsgBox("Cheque/Sequence Numbers must be numeric and 6 long.", vbOKOnly, GetAppTitle)
        txtChqNum.SetFocus
        Exit Sub
    End If
    
    If MsgBox("Are you sure you want to POST these transactions?", vbYesNo, GetAppTitle) = vbNo Then Exit Sub
    
    Last_Supplier_Customer = ""
    Last_Sup_Cust_Id = 0
    
    chqSeq = Val(Trim(txtChqNum.Text)) - 1
    
    
    'Select transactions in this batch
    'NB : MUST BE SORTED BY THIS ORDER...as one cheque/eft can pay for multiple transactions
    txtSQL$ = "SELECT disbursement_view1.transaction_number, disbursement_view1.company_code, disbursement_view1.journal_code, disbursement_view1.journal_type, disbursement_view1.supplier_customer, disbursement_view1.sup_cust_id, disbursement_view1.name, disbursement_view1.description, disbursement_view1.check_no, disbursement_view1.net, disbursement_view1.currency_code, transaction_file.exchange FROM disbursement_view1, transaction_file WHERE disbursement_view1.transaction_number = transaction_file.transaction_number AND disbursement_view1.company_code = " & gCoID & " AND disbursement_view1.batch_no = " & cmbBatch.ItemData(cmbBatch.ListIndex) & " ORDER BY disbursement_view1.supplier_customer, disbursement_view1.sup_cust_id, disbursement_view1.transaction_number"
    If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
        
        i = 0
        Do Until RECSET(0).EOF
            ReDim Preserve trans_no(i)
            'Get Next Transaction#
            trans_no(i) = Val(GetId("TRANSACTION"))
            i = i + 1
            RECSET(0).MoveNext
        Loop
        
        i = 0
        RECSET(0).MoveFirst
        gDB.BeginTrans
        Do Until RECSET(0).EOF
            
            'Determine account info
            txtSQL$ = "SELECT debit_credit, account_number FROM journal WHERE company_code = " & RECSET(0)("company_code") & " AND journal_code = '" & RECSET(0)("journal_code") & "'"
            If ATTEMPT(1, QUERY, txtSQL$, False) > 0 Then
                If RECSET(1)("debit_credit") = "D" Then
                    jnrl$ = "D"
                ElseIf RECSET(1)("debit_credit") = "C" Then
                    jnrl$ = "C"
                End If
                ACCT$ = Trim(RECSET(1)("account_number"))
            End If

            Name = ""
            address1 = ""
            address2 = ""
            address3 = ""
            address4 = ""
            If RECSET(0)("supplier_customer") = "C" Then
                supcust$ = "customer"
                'Retrieve Customer Name and Address Details
                txtSQL$ = "SELECT name, post_address_1, post_address_2, post_address_3, post_city + ', ' + post_state + ' ' + post_zip as post_address_4, paymethod FROM customer_view WHERE customer_id = " & RECSET(0)("sup_cust_id")
                If ATTEMPT(1, QUERY, txtSQL$, False) > 0 Then
                    Name = Trim(RECSET(1)("name"))
                    address1 = Trim(RECSET(1)("post_address_1"))
                    address2 = Trim(RECSET(1)("post_address_2"))
                    address3 = Trim(RECSET(1)("post_address_3"))
                    address4 = Trim(RECSET(1)("post_address_4"))
                    PayMethod = RECSET(1)("paymethod")
                End If
            Else
                supcust$ = "supplier"
                'Retrieve Supplier Name and Address Details
                txtSQL$ = "SELECT name, bil_address_1, bil_address_2, bil_address_3, bil_city + ', ' + bil_state + ' ' + bil_zip as bil_address_4, paymethod FROM supplier_view WHERE supplier_id = " & RECSET(0)("sup_cust_id")
                If ATTEMPT(1, QUERY, txtSQL$, False) > 0 Then
                    Name = Trim(RECSET(1)("name"))
                    address1 = Trim(RECSET(1)("bil_address_1"))
                    address2 = Trim(RECSET(1)("bil_address_2"))
                    address3 = Trim(RECSET(1)("bil_address_3"))
                    address4 = Trim(RECSET(1)("bil_address_4"))
                    PayMethod = RECSET(1)("paymethod")
                End If
            End If

            
            'Cheque/Sequence number must change if there is a change in the supplier/customer
            If RECSET(0)("supplier_customer") <> Last_Supplier_Customer Then
                Last_Supplier_Customer = RECSET(0)("supplier_customer")
                Last_Sup_Cust_Id = RECSET(0)("sup_cust_id")
                chqSeq = chqSeq + 1
                If PayMethod = "E" Then
                    StrChqSeq = "E" + CStr(Trim(chqSeq))
                Else
                    StrChqSeq = CStr(Trim(chqSeq))
                End If
            ElseIf RECSET(0)("sup_cust_id") <> Last_Sup_Cust_Id Then
                Last_Sup_Cust_Id = RECSET(0)("sup_cust_id")
                chqSeq = chqSeq + 1
                If PayMethod = "E" Then
                    StrChqSeq = "E" + CStr(Trim(chqSeq))
                Else
                    StrChqSeq = CStr(Trim(chqSeq))
                End If
            End If

            exchange = Format(RECSET(0)("exchange"), "#0.00000000")
            
            txtSQL$ = "INSERT INTO transaction_file (transaction_number, transaction_date, company_code, journal_code, journal_type, supplier_customer, " & supcust$ & ", name, address_1, address_2, address_3, address_4, status1, open_item, currency_code, exchange, check_MCO, gross, net, description, debit_credit, paid_amt, due_date, creator_id) VALUES "
            txtSQL$ = txtSQL$ & "(" & trans_no(i) & ", '" & Format(Now, gDateFmt) & "', " & RECSET(0)("company_code") & ", '" & RECSET(0)("journal_code") & "', '" & RECSET(0)("journal_type") & "', '" & RECSET(0)("supplier_customer") & "', " & RECSET(0)("sup_cust_id") & ", '" & FixQuote(Name) & "', '" & Left(FixQuote(address1), 49) & "', '" & Left(FixQuote(address2), 49) & "', '" & Left(FixQuote(address3), 49) & "', '" & Left(FixQuote(address4), 49) & "', 1, 0, '" & RECSET(0)("currency_code") & "', " & exchange & ", '" & StrChqSeq & "', CONVERT(money, '" & Round(RECSET(0)("net") / exchange, 2) & "'), CONVERT(money, '" & Round(RECSET(0)("net") / exchange, 2) & "'), 'Batch# " & cmbBatch.ItemData(cmbBatch.ListIndex) & " - Disbursement', '" & jnrl$ & "', 0, '', '" & FixQuote(gUSRID) & "')"
            If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Call MsgBox("Error in this batch.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
                
            'Insert Leg# 0
            txtSQL$ = "INSERT INTO transaction_detail (transaction_number, leg_number, debit_credit, account_number, apply_to, ref_number, description, app_local, app_us, created_by) VALUES "
            txtSQL$ = txtSQL$ & "(" & trans_no(i) & ", 0, '" & jnrl$ & "', '" & ACCT$ & "', 'T', '', '" & FixQuote(Left(RECSET(0)("description"), 49)) & "', CONVERT(money, '" & RECSET(0)("net") & "'), CONVERT(money, '" & Round(RECSET(0)("net") / exchange, 2) & "'), 1)"
            If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Call MsgBox("Error in this batch.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
        
            'Set reverse account entry info
            If jnrl$ = "D" Then
                jnrl$ = "C"
            Else
                jnrl$ = "D"
            End If
            txtSQL$ = "SELECT account_number FROM transaction_file, journal WHERE transaction_file.journal_code = journal.journal_code and transaction_file.company_code = journal.company_code AND transaction_number = " & RECSET(0)("transaction_number")
            If ATTEMPT(1, QUERY, txtSQL$, False) > 0 Then
                acct1$ = Trim(RECSET(1)("account_number"))
            End If
                
            'Insert Leg# 1
            txtSQL$ = "INSERT INTO transaction_detail (transaction_number, leg_number, debit_credit, account_number, apply_to, ref_number, description, app_local, app_us, created_by) VALUES "
            txtSQL$ = txtSQL$ & "(" & trans_no(i) & ", 1, '" & jnrl$ & "', '" & acct1$ & "', 'T', '" & RECSET(0)("transaction_number") & "', CONVERT(varchar(50),'" & FixQuote(RECSET(0)("description")) & "'), CONVERT(money, '" & RECSET(0)("net") & "'), CONVERT(money, '" & Round(RECSET(0)("net") / exchange, 2) & "'), 2)"
            If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Call MsgBox("Error in this batch.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
            
            txtSQL$ = "SELECT net, paid_amt FROM transaction_file WHERE transaction_number = " & RECSET(0)("transaction_number")
            If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                If RECSET(1)("net") = (RECSET(1)("paid_amt") + Round((RECSET(0)("net") / exchange), 2)) Then
                    txtSQL$ = "UPDATE transaction_file SET open_item = 0, paid_amt = paid_amt + " & Round((RECSET(0)("net") / exchange), 2) & " WHERE transaction_number = " & RECSET(0)("transaction_number")
                Else
                    txtSQL$ = "UPDATE transaction_file SET paid_amt = paid_amt + " & Round((RECSET(0)("net") / exchange), 2) & " WHERE transaction_number = " & RECSET(0)("transaction_number")
                End If
                If ATTEMPT(2, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Call MsgBox("Error in this batch.", vbOKOnly, GetAppTitle)
                    Exit Sub
                End If
            End If
            
            'Flag this transaction within the batch as being posted
            txtSQL$ = "UPDATE disbursement SET posted = 1, check_no = '" + Trim(StrChqSeq) + "', posted_date = '" & Now & "', posted_by = '" & Trim(FixQuote(gUSRID)) & "', disb_transaction_number = " & trans_no(i) & " WHERE transaction_number = " & RECSET(0)("transaction_number")
            If ATTEMPT(2, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Call MsgBox("Error in this batch.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
            
            i = i + 1
            RECSET(0).MoveNext
        Loop
        gDB.CommitTrans
    Else
        Call MsgBox("Transactions do not exist in this batch.", vbOKOnly, GetAppTitle)
        Exit Sub
    End If

    cmdPost.enabled = False
    Call MsgBox("Your Transaction(s) has been Successfully Posted.", vbOKOnly, GetAppTitle)

End Sub

Private Sub cmdPrint_Click()
Dim txtSQL$
Dim chqbankbsb As String
Dim chqbankacctnum As String
Dim strWhere As String
Dim rptName As String
Dim frmTxt As String
Dim frmGrpTxt As String
Dim rptTitle As String
Dim param() As String
Dim sort() As String
Dim subfrmTxt() As String
Dim supp As String
Dim cust As String
Dim i As Integer

    If lstSuppCust.ListCount > 0 Then
   
        If cmbOffice.ListIndex < 0 Then
            Call MsgBox("Select an Office.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        If cmbBatch.ListIndex < 0 Then
            Call MsgBox("Select a Batch.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        
        If cmbChqBankAcct.ListIndex < 0 Then
            Call MsgBox("Select a Cheque Bank Account.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
    
        If lstSuppCust.ListIndex >= 0 Then
            If lstSuppCust.selCount <= 0 Then
                Call MsgBox("Select a customer(s)/supplier(s).", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
        Else
            Call MsgBox("No Customers/Suppliers exist in this batch.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
       
        supp = ""
        cust = ""
        'Only include selected suppliers/customers
        If lstSuppCust.Selected(0) = False Then
            For i = 1 To lstSuppCust.ListCount - 1
                If lstSuppCust.Selected(i) = True Then
                    'Add supplier to search criteria
                    If Left(lstSuppCust.List(i), 3) = "(S)" Then
                        If Len(supp) = 0 Then
                            supp = lstSuppCust.ItemData(i)
                        Else
                            supp = supp & ", " & lstSuppCust.ItemData(i)
                        End If
                        'Add customer to search criteria
                    Else
                        If Len(cust) = 0 Then
                            cust = lstSuppCust.ItemData(i)
                        Else
                            cust = cust & ", " & lstSuppCust.ItemData(i)
                        End If
                    End If
                End If
            Next i
        End If
    
        On Error GoTo chequeError
        
        'Retrieve bank details for the selected office
        txtSQL$ = "SELECT coychqbankbsb, coychqbankacctnum FROM eft_bank_accounts WHERE coyOfficeID = " & cmbChqBankAcct.ItemData(cmbChqBankAcct.ListIndex)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            chqbankbsb = Trim(RECSET(0)("coychqBankBSB"))
            chqbankacctnum = Trim(RECSET(0)("coychqBankAcctNum"))
        Else
            Call MsgBox("No Bank Cheque Details exist for this Office.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
    
        'Set the cheque bsb/aqccount number information against the batch
        txtSQL$ = "UPDATE disbursement SET release_date = '" & Format(dtPick.Value, gDateFmt) & "', chq_bsb = '" & Trim(chqbankbsb) & "', chq_bank_acct = '" & Trim(chqbankacctnum) & "' WHERE batch_no = " & cmbBatch.ItemData(cmbBatch.ListIndex)
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            Exit Sub
        End If
        
        frmTxt$ = "{disbursement_view2.batch_no} = " & cmbBatch.ItemData(cmbBatch.ListIndex)
        If supp <> "" And cust <> "" Then
            frmTxt$ = frmTxt$ & " AND (({disbursement_view2.supplier_customer} = 'S' AND {disbursement_view2.sup_cust_id} IN [" & supp & "]) OR ({disbursement_view2.supplier_customer} = 'C' AND {disbursement_view2.sup_cust_id} IN [" & cust & "]))"
        End If
        If supp <> "" And cust = "" Then
            frmTxt$ = frmTxt$ & " AND {disbursement_view2.supplier_customer} = 'S' AND {disbursement_view2.sup_cust_id} IN [" & supp & "]"
        End If
        If supp = "" And cust <> "" Then
            frmTxt$ = frmTxt$ & " AND {disbursement_view2.supplier_customer} = 'C' AND {disbursement_view2.sup_cust_id} IN [" & cust & "]"
        End If
                
        ReDim param(0)
        ReDim sort(0)
        ReDim subfrmTxt(0)
        frmGrpTxt = ""
        rptTitle = "Cheques"
        '***NOTE***
        'The correct MICR fonts need to be installed on users computers for this report to work correctly
        rptName = gRPTDIR & "cheque.rpt"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())

    End If
    
    Exit Sub

chequeError:
    Ehandler Err.Number, Err.Description
    Exit Sub

End Sub

Private Sub cmdSaveEFT_Click()
 ' Set CancelError is True
  CommonDialog1.CancelError = True
  On Error GoTo ErrHandler
  ' Set flags
  CommonDialog1.flags = cdlOFNHideReadOnly
  ' Set filters
  CommonDialog1.Filter = "All Files (*.*)"
  ' Specify default filter
  CommonDialog1.FilterIndex = 2
  ' Display the Open dialog box
  CommonDialog1.ShowOpen
  ' Display name of selected file
  txtFileName.Text = Trim(CommonDialog1.fileName)
  Exit Sub
  
ErrHandler:
  'User pressed the Cancel button
  Exit Sub
End Sub

Private Sub cmdViewRemit_Click()
Dim frmTxt$, txtSQL$, frmGrpTxt$
Dim rptName As String
Dim rptTitle As String
Dim param() As String
Dim sort() As String
Dim subfrmTxt() As String
Dim txtSupp As String
Dim supp As String
Dim txtCust As String
Dim cust As String
Dim i As Integer

    If lstSuppCust.ListCount > 0 Then
        If lstSuppCust.ListIndex >= 0 Then
            If lstSuppCust.selCount <= 0 Then
                Call MsgBox("Select a customer(s)/supplier(s).", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        Else
            Call MsgBox("No Suppliers/Customers exist in this batch.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
       
        'Determine supplier/customer selection criteria
        txtSupp = ""
        txtCust = ""
        supp = ""
        cust = ""
        'Only include selected suppliers/customers
        If lstSuppCust.Selected(0) = False Then
            For i = 1 To lstSuppCust.ListCount - 1
                If lstSuppCust.Selected(i) = True Then
                    'Add supplier to search criteria
                    If Left(lstSuppCust.List(i), 3) = "(S)" Then
                        If Len(txtSupp) = 0 Then
                            txtSupp = mId(lstSuppCust.List(i), 4)
                            supp = lstSuppCust.ItemData(i)
                        Else
                            txtSupp = txtSupp & "," & mId(lstSuppCust.List(i), 4)
                            supp = supp & ", " & lstSuppCust.ItemData(i)
                        End If
                        'Set the remitt date
                        txtSQL$ = "UPDATE disbursement SET remitt_date = '" & Format(dtRemitt.Value, gDateFmt) & " " & Format(time) & "' WHERE company_code = " & gCoID & " AND batch_no = " & cmbBatch.ItemData(cmbBatch.ListIndex) & " AND supplier_customer = 'S' AND sup_cust_id = " & lstSuppCust.ItemData(i)
                        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                            MsgBox "Could not update remittance date. Contact Helpdesk", vbOKOnly, GetAppTitle
                            Exit Sub
                        End If
                    'Add customer to search criteria
                    Else
                        If Len(txtCust) = 0 Then
                            txtCust = mId(lstSuppCust.List(i), 4)
                            cust = lstSuppCust.ItemData(i)
                        Else
                            txtCust = txtCust & "," & mId(lstSuppCust.List(i), 4)
                            cust = cust & ", " & lstSuppCust.ItemData(i)
                        End If
                        'Set the remitt date
                        txtSQL$ = "UPDATE disbursement SET remitt_date = '" & Format(dtRemitt.Value, gDateFmt) & " " & Format(time) & "' WHERE company_code = " & gCoID & " AND batch_no = " & cmbBatch.ItemData(cmbBatch.ListIndex) & " AND supplier_customer = 'C' AND sup_cust_id = " & lstSuppCust.ItemData(i)
                        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                            MsgBox "Could not update remittance date. Contact Helpdesk", vbOKOnly, GetAppTitle
                            Exit Sub
                        End If
                        
                    End If
                End If
            Next i
        Else
            For i = 1 To lstSuppCust.ListCount - 1
                'Add supplier to search criteria
                If Left(lstSuppCust.List(i), 3) = "(S)" Then
                    If Len(txtSupp) = 0 Then
                        txtSupp = mId(lstSuppCust.List(i), 4)
                        supp = lstSuppCust.ItemData(i)
                    Else
                        txtSupp = txtSupp & "," & mId(lstSuppCust.List(i), 4)
                        supp = supp & ", " & lstSuppCust.ItemData(i)
                    End If
                    'Set the remitt date
                    txtSQL$ = "UPDATE disbursement SET remitt_date = '" & Format(dtRemitt.Value, gDateFmt) & " " & Format(time) & "' WHERE company_code = " & gCoID & " AND batch_no = " & cmbBatch.ItemData(cmbBatch.ListIndex) & " AND supplier_customer = 'S' AND sup_cust_id = " & lstSuppCust.ItemData(i)
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                        MsgBox "Could not update remittance date. Contact Helpdesk", vbOKOnly, GetAppTitle
                        Exit Sub
                    End If
                'Add customer to search criteria
                Else
                    If Len(txtCust) = 0 Then
                        txtCust = mId(lstSuppCust.List(i), 4)
                        cust = lstSuppCust.ItemData(i)
                    Else
                        txtCust = txtCust & "," & mId(lstSuppCust.List(i), 4)
                        cust = cust & ", " & lstSuppCust.ItemData(i)
                    End If
                    'Set the remitt date
                    txtSQL$ = "UPDATE disbursement SET remitt_date = '" & Format(dtRemitt.Value, gDateFmt) & " " & Format(time) & "' WHERE company_code = " & gCoID & " AND batch_no = " & cmbBatch.ItemData(cmbBatch.ListIndex) & " AND supplier_customer = 'C' AND sup_cust_id = " & lstSuppCust.ItemData(i)
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                        MsgBox "Could not update remittance date. Contact Helpdesk", vbOKOnly, GetAppTitle
                        Exit Sub
                    End If
                    
                End If
            Next i
        End If
    
        If supp <> "" Then
            frmTxt$ = "({disbursement_view1.company_code} = " & gCoID & " AND {disbursement_view1.batch_no} = " & cmbBatch.ItemData(cmbBatch.ListIndex) & " AND {disbursement_view1.supplier_customer} = 'S' AND {disbursement_view1.sup_cust_id} IN [" & supp & "])"
        End If
        If cust <> "" Then
            If frmTxt$ <> "" Then
                frmTxt$ = frmTxt$ & " OR "
            End If
            frmTxt$ = "({disbursement_view1.company_code} = " & gCoID & " AND {disbursement_view1.batch_no} = " & cmbBatch.ItemData(cmbBatch.ListIndex) & " AND {disbursement_view1.supplier_customer} = 'C' AND {disbursement_view1.sup_cust_id} IN [" & cust & "])"
        End If
        If frmTxt$ = "" Then
            frmTxt$ = "{disbursement_view1.company_code} = " & gCoID & " AND {disbursement_view1.batch_no} = " & cmbBatch.ItemData(cmbBatch.ListIndex)
        End If
    
        'Select only EFT transactions
        If opt(0).Value = True Then
            frmTxt$ = frmTxt$ & " AND {disbursement_view1.paymethod} = 'E'"
        Else    'Cheque transactions
            frmTxt$ = frmTxt$ & " AND {disbursement_view1.paymethod} = 'C'"
        End If
        
        ReDim param(3)
        param(1) = CStr(chkResInfo.Value)
        param(2) = CStr(gOffID) 'cmbOffice.ItemData(cmbOffice.ListIndex)
        param(3) = CStr(gDeptID)
        ReDim sort(0)
        ReDim subfrmTxt(0)
        frmGrpTxt = ""
        rptTitle = "Disbursement Remittances"
        rptName = gRPTDIR & "disbRemittance.rpt"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    Else
        Call MsgBox("No Suppliers/Customers exist in this batch.", vbExclamation, GetAppTitle)
        Exit Sub
    End If

End Sub

Private Sub Form_Load()
Dim txtSQL As String
Dim i As Integer

    Loading = True
    
    'Set Batch From/To Dates
    For i = 0 To 1
        DTBtchPick(i).Format = dtpCustom
        DTBtchPick(i).CustomFormat = gDateFmt
    Next i
    DTBtchPick(0).Value = Format(DateAdd("m", -1, Now), gDateFmt)  'Two weeks prior to current date
    DTBtchPick(1).Value = Format(Now, gDateFmt) 'Current date

    'Load Offices
    txtSQL = "SELECT office_id, office_name FROM office where company_code = " & gCoID & " ORDER BY office_name"
    Call LoadBox(cmbOffice, txtSQL, 0)
    Call ChooseItem(cmbOffice, gOffID)
    
    'Set Release Date
    dtPick.Format = dtpCustom
    dtPick.CustomFormat = gDateFmt
    dtPick.Value = Format(Now, gDateFmt)

    'Set Remittance Date
    dtRemitt.Format = dtpCustom
    dtRemitt.CustomFormat = gDateFmt
    dtRemitt.Value = Format(Now, gDateFmt)
    
    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub lstSuppCust_Click()
Dim i As Integer
    
    'Select/Deselect appropriate suppliers/customers within the list
    If lstSuppCust.ListIndex = 0 Then
        For i = 1 To lstSuppCust.ListCount - 1
            lstSuppCust.Selected(i) = False
        Next i
    Else
        lstSuppCust.Selected(0) = False
    End If
End Sub
Private Sub opt_Click(Index As Integer)
    If cmbBatch.ListCount > 0 Then
    'EFT
    If opt(0).Value = True Then
        txtSQL = "SELECT DISTINCT sup_cust_id, '(' + supplier_customer + ')' + name as name FROM disbursement_view1 WHERE office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " AND batch_no = " & cmbBatch.ItemData(cmbBatch.ListIndex) & " AND paymethod = 'E' ORDER BY name"
    Else    'Cheque
        txtSQL = "SELECT DISTINCT sup_cust_id, '(' + supplier_customer + ')' + name as name FROM disbursement_view1 WHERE office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " AND batch_no = " & cmbBatch.ItemData(cmbBatch.ListIndex) & " AND paymethod = 'C' ORDER BY name"
    End If
    Call LoadBox_wText(lstSuppCust, txtSQL, 0, vALL)
    End If
End Sub
Private Sub txtChqNum_GotFocus()
    'select text on focus
    txtChqNum.SelStart = 0
    txtChqNum.SelLength = Len(txtChqNum)
End Sub
Sub CDO_Fax(recipient_fax As String, sender_fax As String, subject As String, body As String, attachment As String)
Dim iMsg  As New CDO.message
Dim iConf As New CDO.Configuration
Dim FLDS  As ADODB.fields

'NOTE!! This subroutine assumes a Crystal Sesion Object is open.
'Send the report as fax.
'Input fields:  recipient_address: fax to number with "fax:@" prefix
'               sender_address: fax from number
'               ??subject: text in fax??
'               ??body: text to appear in fax body??
'               attachment: address of file to fax


    Set iConf = New CDO.Configuration
    Set FLDS = iConf.fields
    
    FLDS(cdoSendUsingMethod) = cdoSendUsingPort
    FLDS(cdoSMTPServer) = "smtp_cheltenham"
    FLDS(cdoSMTPServerPort) = 25
    FLDS(cdoSMTPAuthenticate) = cdoAnonymous
    FLDS.Update
    Set iMsg = CreateObject("CDO.Message")

    With iMsg
    Set .Configuration = iConf
         .To = "fax.maker@aptouring.com.au"
         .From = sender_fax
         .subject = subject
         .TextBody = body
         .AddAttachment attachment
         .Send
    End With

    Set iMsg = Nothing
    Set iConf = Nothing
    Set FLDS = Nothing
   
End Sub
Sub MAPI_startSession()
    With frmMAPI.MAPISession1
        .DownLoadMail = False
        .UserName = gUSRID
        .Password = ""
        .SignOn
    End With
End Sub
Sub MAPI_endSession()
    frmMAPI.MAPISession1.SignOff
End Sub
Sub MAPI_Fax(recipient_fax As String, sender_fax As String, subject As String, body As String, attachment As String)

    With frmMAPI.MAPIMessages1
        .SessionID = frmMAPI.MAPISession1.SessionID
        .Compose
        .MsgSubject = subject
        .MsgNoteText = Trim(body) + vbCr + vbLf
        .AttachmentIndex = 0
        .AttachmentPosition = Len((.MsgNoteText)) - 1
        .AttachmentPathName = attachment
        .RecipIndex = 0
        .RecipDisplayName = recipient_fax
        .RecipAddress = recipient_fax
        .AddressResolveUI = False
        If UCase(Left$(.RecipAddress, 5)) = "SMTP:" Then
            .RecipAddress = Right$(.RecipAddress, Len(.RecipAddress) - 5)
            .RecipDisplayName = .RecipAddress
            .msgtype = "SMTP"
            .ResolveName
        End If
        .Send False
    End With

End Sub
