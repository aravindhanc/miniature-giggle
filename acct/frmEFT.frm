VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmEFT 
   Caption         =   "Electronic Funds Transfer"
   ClientHeight    =   3885
   ClientLeft      =   3375
   ClientTop       =   3180
   ClientWidth     =   5985
   LinkTopic       =   "Form1"
   ScaleHeight     =   3885
   ScaleWidth      =   5985
   Begin VB.CommandButton cmd 
      Caption         =   "Transaction List (External)"
      Height          =   495
      Index           =   3
      Left            =   2280
      TabIndex        =   7
      Top             =   3240
      Width           =   1815
   End
   Begin VB.CommandButton cmd 
      Caption         =   "Transaction List (Internal)"
      Height          =   495
      Index           =   2
      Left            =   240
      TabIndex        =   6
      Top             =   3240
      Width           =   1815
   End
   Begin VB.CommandButton cmd 
      Caption         =   "Post && Delete EFT File"
      Height          =   375
      Index           =   1
      Left            =   2280
      TabIndex        =   5
      Top             =   2760
      Width           =   1815
   End
   Begin VB.CommandButton cmd 
      Caption         =   "Exit"
      Height          =   495
      Index           =   4
      Left            =   4320
      TabIndex        =   8
      Top             =   3240
      Width           =   1335
   End
   Begin VB.TextBox txtBatch 
      Height          =   285
      Left            =   2040
      MaxLength       =   20
      TabIndex        =   1
      Top             =   960
      Width           =   1695
   End
   Begin VB.TextBox txtFileName 
      Height          =   315
      Left            =   2040
      MaxLength       =   20
      TabIndex        =   3
      Top             =   2040
      Width           =   3015
   End
   Begin VB.CommandButton cmd 
      Caption         =   "Create EFT File"
      Height          =   375
      Index           =   0
      Left            =   240
      TabIndex        =   4
      Top             =   2760
      Width           =   1815
   End
   Begin VB.ComboBox cmbOffice 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   2040
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   120
      Width           =   3615
   End
   Begin MSComCtl2.DTPicker dtPick 
      Height          =   300
      Left            =   2040
      TabIndex        =   2
      Top             =   1320
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   529
      _Version        =   393216
      CustomFormat    =   "d MMM yyyy"
      Format          =   62062595
      CurrentDate     =   36942
   End
   Begin VB.Label lblDir 
      AutoSize        =   -1  'True
      Caption         =   "c:\temp\"
      Height          =   195
      Left            =   1200
      TabIndex        =   13
      Top             =   2040
      Width           =   630
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "File Name:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   4
      Left            =   2040
      TabIndex        =   12
      Top             =   1800
      Width           =   975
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
      Left            =   600
      TabIndex        =   11
      Top             =   1343
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Batch#:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   1200
      TabIndex        =   10
      Top             =   975
      Width           =   615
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
      TabIndex        =   9
      Top             =   150
      Width           =   615
   End
End
Attribute VB_Name = "frmEFT"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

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
'
'=====================================================

Private Sub CreateEFT_AUS()

'    Dim db              As Database
    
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
    txtSQL$ = "SELECT coyBankBSB, coyBankAcctNum, coyEFTPOSUserNumber, coyEFTPOSShortName, coyBankAbbrev FROM eft_bank_accounts WHERE coyOfficeID = " & cmbOffice.ItemData(cmbOffice.ListIndex)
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
    'txtSQL$ = "SELECT * FROM eft_disbursement_view WHERE company_code = " & gCoID & " and batch_no = " & Trim$(txtBatch.Text)
    txtSQL$ = "SELECT company_code, batch_no, paymethod, bankaccttitle, bankbsb, bankacctnum, sum(net) as net, sup_cust_id , supplier_customer FROM disbursement_view1 WHERE company_code = " & gCoID & " AND batch_no = " & Trim$(txtBatch.Text) & " AND paymethod = 'E' GROUP BY batch_no, company_code, paymethod, bankaccttitle, bankbsb, bankacctnum, sup_cust_id, supplier_customer"
    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
    If rcds& > 0 Then
  
        oFile = Trim$(lblDir) & Trim$(txtFileName.Text)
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
            detRec.LodgRef = "APT EFT #" & Trim$(txtBatch.Text) & ""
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

    'Dim db              As Database
    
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
    Dim a               As Long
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
    txtSQL$ = "SELECT coyBankBSB, coyBankAcctNum, coyEFTPOSUserNumber, coyEFTPOSShortName, coyBankAbbrev FROM eft_bank_accounts WHERE coyOfficeID = " & cmbOffice.ItemData(cmbOffice.ListIndex)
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
    'txtSQL$ = "SELECT * FROM eft_disbursement_view WHERE company_code = " & gCoID & " and batch_no = " & Trim$(txtBatch.Text)
    txtSQL$ = "SELECT company_code, batch_no, paymethod, bankaccttitle, bankbsb, bankacctnum, sum(net) as net, sup_cust_id , supplier_customer FROM disbursement_view WHERE company_code = " & gCoID & " AND batch_no = " & Trim$(txtBatch.Text) & " AND paymethod = 'E' GROUP BY batch_no, company_code, paymethod, bankaccttitle, bankbsb, bankacctnum, sup_cust_id, supplier_customer"
    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
    If rcds& > 0 Then
    
'========   Format the NZ account format string

        b = coyBSB
        a = coyAcct
        bx = Format(b, "000000")
        ax = Format(a, "00000000")
        nzCoyAcct = bx & ax & "0000"
        
        oFile = "c:\program files\odyssey\" & Trim$(txtFileName.Text)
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
                .ThisPartyPartic = Trim$(txtBatch.Text)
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
Sub ProcessEFT()
    If cmbOffice.ListIndex < 0 Then
        Call MsgBox("Select an Office.", vbOKOnly, GetAppTitle)
        Exit Sub
    End If
    If Trim$(txtBatch.Text) = "" Then
        Call MsgBox("Enter a Batch number.", vbOKOnly, GetAppTitle)
        Exit Sub
    Else
        If Not IsNumeric(txtBatch.Text) Then
            Call MsgBox("Batch number must be numeric.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
    End If
    If Trim$(txtFileName.Text) = "" Then
        Call MsgBox("Enter a File Name.", vbOKOnly, GetAppTitle)
        Exit Sub
    End If
    Select Case cmbOffice.ItemData(cmbOffice.ListIndex)
    Case 1: 'APT Australia
        Call CreateEFT_AUS
    Case 13: 'APT New Zealand
        Call CreateEFT_NZ
    Case Else:
        Call MsgBox("EFT is NOT AVAILABLE for this office", vbOKOnly)
        Exit Sub
    End Select
'    Unload Me
    Exit Sub

End Sub
Sub PostEFTFile(ByVal batch As Integer)
Dim txtSQL$, supcust$, jnrl$, ACCT$, acct1$, trns$
Dim trans_no() As Long
Dim exchange As String
Dim i As Integer
    
    Select Case cmbOffice.ItemData(cmbOffice.ListIndex)
    Case 1: 'APT Australia
        Call CreateEFT_AUS
    Case 13: 'APT New Zealand
        Call CreateEFT_NZ
    Case Else:
        Call MsgBox("EFT is NOT AVAILABLE for this office", vbOKOnly)
        Exit Sub
    End Select
   
    txtSQL$ = "SELECT transaction_number, leg_number, company_code, journal_code, journal_type, supplier_customer, sup_cust_id, name, address_1, address_2, address_3, address_4, description, check_no, check_amt, net, currency_code FROM disbursement WHERE company_code = " & gCoID & " AND batch_no = " & batch & " ORDER BY leg_number"
    If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
        i = 0
        Do Until RECSET(0).EOF
            ReDim Preserve trans_no(i)
            trans_no(i) = Val(GetId("TRANSACTION"))
            If trans_no(i) <= 0 Then
                MsgBox "Error Generating Transaction Number.  Please Try Again.", vbExclamation, GetAppTitle
                Exit Sub
            End If
            i = i + 1
            RECSET(0).MoveNext
        Loop
        
        i = 0
        RECSET(0).MoveFirst
        gDB.BeginTrans
        Do Until RECSET(0).EOF
            txtSQL$ = "SELECT debit_credit, account_number FROM journal WHERE company_code = " & RECSET(0)("company_code") & " AND journal_code = '" & RECSET(0)("journal_code") & "'"
            If ATTEMPT(1, QUERY, txtSQL$, False) > 0 Then
                If RECSET(1)("debit_credit") = "D" Then
                    jnrl$ = "D"
                ElseIf RECSET(1)("debit_credit") = "C" Then
                    jnrl$ = "C"
                End If
                ACCT$ = Trim$(RECSET(1)("account_number"))
            End If
                
            If RECSET(0)("supplier_customer") = "C" Then
                supcust$ = "customer"
            Else
                supcust$ = "supplier"
            End If
                
            txtSQL$ = "SELECT exchange, curr_start_date FROM curr WHERE currency_type = 2 AND currency_code = '" & RECSET(0)("currency_code") & "' AND base_currency = '" & gCurr & "' AND curr_start_date <= '" & Format(Now(), gDateFmt) & "' ORDER BY curr_start_date DESC"
            If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                exchange = Format(RECSET(1)("exchange"), "#0.00000000")
            Else
                exchange = Format(1, "#0.00000000")
            End If
                
            txtSQL$ = "INSERT INTO transaction_file (transaction_number, transaction_date, company_code, journal_code, journal_type, supplier_customer, " & supcust$ & ", name, address_1, address_2, address_3, address_4, status1, open_item, currency_code, exchange, check_MCO, gross, net, description, debit_credit, paid_amt, due_date, creator_id) VALUES "
            txtSQL$ = txtSQL$ & "(" & trans_no(i) & ", '" & Format(Now, gDateFmt) & "', " & RECSET(0)("company_code") & ", '" & RECSET(0)("journal_code") & "', '" & RECSET(0)("journal_type") & "', '" & RECSET(0)("supplier_customer") & "', " & RECSET(0)("sup_cust_id") & ", '" & FixQuote(RECSET(0)("name")) & "', '" & Left$(FixQuote(RECSET(0)("address_1")), 49) & "', '" & Left$(FixQuote(RECSET(0)("address_2")), 49) & "', '" & Left$(FixQuote(RECSET(0)("address_3")), 49) & "', '" & Left$(FixQuote(RECSET(0)("address_4")), 49) & "', 1, 0, '" & RECSET(0)("currency_code") & "', " & exchange & ", '" & Trim$(FixQuote(RECSET(0)("check_no"))) & "', CONVERT(money, '" & Round(RECSET(0)("net") / exchange, 2) & "'), CONVERT(money, '" & Round(RECSET(0)("net") / exchange, 2) & "'), 'Batch# " & batch & " - Cheque Paid', '" & jnrl$ & "', 0, '', '" & FixQuote(gUSRID) & "')"
            If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Call MsgBox("Error with this batch.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
                
            txtSQL$ = "INSERT INTO transaction_detail (transaction_number, leg_number, debit_credit, account_number, apply_to, ref_number, description, app_local, app_us, created_by) VALUES "
            txtSQL$ = txtSQL$ & "(" & trans_no(i) & ", 0, '" & jnrl$ & "', '" & ACCT$ & "', 'T', '', '" & FixQuote(RECSET(0)("description")) & "', CONVERT(money, '" & RECSET(0)("net") & "'), CONVERT(money, '" & Round(RECSET(0)("net") / exchange, 2) & "'), 1)"
            If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Call MsgBox("Error with this batch.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
        
            If jnrl$ = "D" Then
                jnrl$ = "C"
            Else
                jnrl$ = "D"
            End If
                
            txtSQL$ = "SELECT account_number FROM transaction_file, journal WHERE transaction_file.journal_code = journal.journal_code and transaction_file.company_code = journal.company_code AND transaction_number = " & RECSET(0)("transaction_number")
            If ATTEMPT(1, QUERY, txtSQL$, False) > 0 Then
                acct1$ = Trim$(RECSET(1)("account_number"))
            End If
                
            txtSQL$ = "INSERT INTO transaction_detail (transaction_number, leg_number, debit_credit, account_number, apply_to, ref_number, description, app_local, app_us, created_by) VALUES "
            txtSQL$ = txtSQL$ & "(" & trans_no(i) & ", 1, '" & jnrl$ & "', '" & acct1$ & "', 'T', '" & RECSET(0)("transaction_number") & "', CONVERT(varchar(50),'" & FixQuote(RECSET(0)("description")) & "'), CONVERT(money, '" & RECSET(0)("net") & "'), CONVERT(money, '" & Round(RECSET(0)("net") / exchange, 2) & "'), 2)"
            If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Call MsgBox("Error with this batch.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
            
            If RECSET(0)("transaction_number") > 0 Then
                txtSQL$ = "SELECT net, paid_amt FROM transaction_file WHERE transaction_number = " & RECSET(0)("transaction_number")
                If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                    If RECSET(1)("net") = (RECSET(1)("paid_amt") + Round((RECSET(0)("net") / exchange), 2)) Then
                        txtSQL$ = "UPDATE transaction_file SET open_item = 0, paid_amt = paid_amt + " & Round((RECSET(0)("net") / exchange), 2) & " WHERE transaction_number = " & RECSET(0)("transaction_number")
                    Else
                        txtSQL$ = "UPDATE transaction_file SET paid_amt = paid_amt + " & Round((RECSET(0)("net") / exchange), 2) & " WHERE transaction_number = " & RECSET(0)("transaction_number")
                    End If
                    If ATTEMPT(2, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Call MsgBox("Error with this batch.", vbOKOnly, GetAppTitle)
                        Exit Sub
                    End If
                End If
            End If
            
            i = i + 1
            RECSET(0).MoveNext
        Loop
        
        txtSQL$ = "DELETE FROM disbursement WHERE company_code = " & gCoID & " AND batch_no = " & batch
        If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
            gDB.RollbackTrans
            Call MsgBox("Error with this batch.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        gDB.CommitTrans
    Else
        Call MsgBox("Transactions do not exist in this batch.", vbOKOnly, GetAppTitle)
        Exit Sub
    End If

    gCHANGE = True
    Call MsgBox("Your Transaction(s) has been Successfully Posted.", vbOKOnly, GetAppTitle)

End Sub

Private Sub cmd_Click(Index As Integer)
Dim frmTxt As String
Dim frmGrpTxt$
Dim sort() As String
Dim rptName As String
Dim rptTitle As String
Dim param() As String
Dim subfrmTxt() As String
    
    Select Case Index
    Case 0: 'Create EFT File
        Call ProcessEFT
    Case 1: 'Post EFT Transactions
        If Trim$(txtBatch.Text) = "" Then
            Call MsgBox("Enter a Batch number.", vbOKOnly, GetAppTitle)
            Exit Sub
        Else
            If Not IsNumeric(txtBatch.Text) Then
                Call MsgBox("Batch number must be numeric.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
        End If
        Call PostEFTFile(Val(Trim$(txtBatch.Text)))
    Case 2: 'Transaction List (Internal)
        If Trim$(txtBatch.Text) = "" Then
            Call MsgBox("Enter a Batch number.", vbOKOnly, GetAppTitle)
            Exit Sub
        Else
            If Not IsNumeric(txtBatch.Text) Then
                Call MsgBox("Batch number must be numeric.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
        End If
        ReDim param(0)
        ReDim sort(0)
        ReDim subfrmTxt(0)
        frmGrpTxt = ""
        frmTxt$ = "{company.company_code} = " & gCoID & " AND {disbursement_view1.batch_no} = " & Val(Trim$(txtBatch.Text)) & " AND {disbursement_view1.paymethod} = 'E'"
        rptName = gRPTDIR & "Disb_Internal.rpt"
        rptTitle = "Detailed EFT Transaction List For Batch# " & Trim$(txtBatch.Text) & " (Internal Use Only)"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    Case 3: 'Transaction List (External)
        If Trim$(txtBatch.Text) = "" Then
            Call MsgBox("Enter a Batch number.", vbOKOnly, GetAppTitle)
            Exit Sub
        Else
            If Not IsNumeric(txtBatch.Text) Then
                Call MsgBox("Batch number must be numeric.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
        End If
        ReDim param(0)
        ReDim sort(0)
        ReDim subfrmTxt(0)
        frmGrpTxt = ""
        frmTxt$ = "{company.company_code} = " & gCoID & " AND {disbursement_view1.batch_no} = " & Val(Trim$(txtBatch.Text)) & " AND {disbursement_view1.paymethod} = 'E'"
        rptName = gRPTDIR & "Disb_External.rpt"
        rptTitle = "Detailed EFT Transaction List"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    Case 4:
        Unload Me
        Exit Sub
    End Select

End Sub

Private Sub Form_Load()
    dtPick.Value = Format(Now, gDateFmt)
    txtSQL$ = "SELECT office_id, office_name FROM office where company_code = " & gCoID & " ORDER BY office_name"
    Call LoadBox(cmbOffice, txtSQL$, 0)
End Sub

