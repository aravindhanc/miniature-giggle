Attribute VB_Name = "modSTArchiveAgentSearch"
Option Explicit

Public Type spacetrack_AgentRec
    UniqueID            As String
    PhoneKey            As String
    NameKey             As String
    AgencyName          As String
    Addr1               As String
    Addr2               As String
    Addr3               As String
    CityState           As String
    Country             As String
    PCode               As String
    PhoneNumber         As String
    Phone1800           As String
    fax                 As String
    PostalAddr          As String
    License             As String
    InvcWhen            As Integer
    CommPct             As Long
    Contact             As String
    Geog                As String
    Category            As String
    RepCode             As String
    RepArea             As String
    RepState            As String
    MarketArea          As String
    HoldInvoice         As Boolean
    DirectLett          As Boolean
    DirectAgent         As Boolean
    TradeStop           As Boolean
    Ranking             As Long
    DateCreated         As Date
    CreditDays          As Integer
    AgentClass          As Long
    BroxProduced        As Boolean
    EMailAddress        As String
    MailoutType         As Long
    HeadOffice          As Boolean
    AgencyType          As Long
    CreatedBy           As String
    BillToAgentID       As Long
    BankAccountTitle    As String
    BankBSBNumber       As String
    BankAccountNumber   As String
    PayMethod           As Integer
    PrintStatement      As Boolean
    CreditLimit         As Double
    IDLine              As String
End Type


Global Const GC_AgentSearchCols As Integer = 8    'Agent search grid
Global GV_AgentSearchDispWidth(0 To GC_AgentSearchCols - 1) As Integer

Global GV_PassedAgentID     As Long
Global G_AgentRec           As spacetrack_AgentRec
'
'
'=====================================================


Public Sub LoadAgentGridSettings()
    GV_AgentSearchDispWidth(0) = 1725
    GV_AgentSearchDispWidth(1) = 1200
    GV_AgentSearchDispWidth(2) = 1725
    GV_AgentSearchDispWidth(3) = 720
    GV_AgentSearchDispWidth(4) = 645
    GV_AgentSearchDispWidth(5) = 570
    GV_AgentSearchDispWidth(6) = 1500
    GV_AgentSearchDispWidth(7) = 0
End Sub

Public Sub SetAgencyGlobalObject(sAgencyID As String)

    Dim aSet            As ADODB.Recordset
    Dim aSetOpen        As Boolean
    Dim aSQL            As String
    
    Dim tmpO            As spacetrack_AgentRec
    Dim lAgencyID       As String
    Dim i               As Long
    Dim bSQL            As String
        
    aSetOpen = False
    bSQL = "SELECT * FROM Agents WHERE "
    On Error GoTo SAGO_Err
    
    With tmpO
        .Addr1 = ""
        .Addr1 = ""
        .Addr3 = ""
        .AgencyName = ""
        .AgencyType = 0
        .AgentClass = 0
        .BankAccountNumber = ""
        .BankAccountTitle = ""
        .BankBSBNumber = ""
        .BillToAgentID = 0
        .BroxProduced = False
        .Category = ""
        .CityState = ""
        .CommPct = 0
        .Contact = ""
        .Country = ""
        .CreatedBy = ""
        .DateCreated = Date
        .DirectAgent = False
        .DirectLett = False
        .EMailAddress = ""
        .fax = ""
        .Geog = ""
        .HeadOffice = False
        .HoldInvoice = False
        .IDLine = ""
        .InvcWhen = 0
        .License = ""
        .MailoutType = 0
        .MarketArea = ""
        .NameKey = ""
        .PayMethod = 0
        .PCode = ""
        .Phone1800 = ""
        .PhoneKey = ""
        .PhoneNumber = ""
        .PostalAddr = ""
        .PrintStatement = False
        .Ranking = 0
        .RepArea = ""
        .RepCode = ""
        .RepState = ""
        .TradeStop = False
        .UniqueID = 0
    End With
    
    G_AgentRec = tmpO
    
    lAgencyID = NullToS(sAgencyID)
    aSQL = bSQL & "AgenKey='" & NullToS(lAgencyID) & "'"
    Set aSet = New ADODB.Recordset
    aSet.Open aSQL, gSTDB, adOpenForwardOnly, adLockReadOnly
    aSetOpen = True
    
    If Not aSet.EOF Then aSet.MoveFirst
    If aSet.EOF Then GoTo SAGO_End
    
    With tmpO
        .Addr1 = NullToS(aSet![Addr1])
        .Addr2 = NullToS(aSet![Addr2])
        .Country = NullToS(aSet![Country])
        .PCode = NullToS(aSet![PCode])
        .RepArea = NullToS(aSet![RepArea])
        .RepCode = NullToS(aSet![RepCode])
        .RepState = NullToS(aSet![RepState])
        .Geog = NullToS(aSet![Geog])
        .AgencyName = NullToS(aSet![AgencyActualName])
        .AgencyType = intNullToZero(aSet![Type])
        .Category = NullToS(aSet![rtlc])
        .CityState = NullToS(aSet![city])
        If .AgencyType = 2 Then
            .DirectAgent = True
        Else
            .DirectAgent = False
        End If
        .fax = NullToS(aSet![FaxNo])
        .PhoneKey = NullToS(aSet![AgenID])
        .PhoneNumber = NullToS(aSet![AgentPhone])
        .UniqueID = intNullToZero(aSet![AgenKey])
        .IDLine = _
            .PhoneNumber & "  " & _
            .AgencyName & " " & .Addr1 & _
            " " & .PCode
    End With
    
    G_AgentRec = tmpO
    
SAGO_End:
    On Error Resume Next
    If aSetOpen Then
        aSetOpen = False
        aSet.Close
        Set aSet = Nothing
    End If
    Exit Sub
    
SAGO_Err:
    Ehandler Err.Number, Err.Description
    GoTo SAGO_End
    
End Sub


