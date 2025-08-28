Attribute VB_Name = "modDBGlobal"
Option Explicit
Option Base 0

Global gIniFilePath         As String   'Path name to ini file
Global gCommandLine         As String

Global Const gcMaxDB                    As Integer = 32
Global gDBTitle(0 To gcMaxDB - 1)       As String
Global gDBConnString(0 To gcMaxDB - 1)  As String
Global gDBODBC(0 To gcMaxDB - 1)        As String
Global gDBType(0 To gcMaxDB - 1)        As Integer
Global gDBTrusted(0 To gcMaxDB - 1)     As Boolean
Global gDBDirAttach(0 To gcMaxDB - 1)   As String
Global gDBDirReport(0 To gcMaxDB - 1)   As String
Global gDBDirWork(0 To gcMaxDB - 1)     As String
Global gDBDirHelp(0 To gcMaxDB - 1)     As String
Global gDBDirDoc(0 To gcMaxDB - 1)      As String
Global gDBDirEDoc(0 To gcMaxDB - 1)     As String
Global gDBDirWeb(0 To gcMaxDB - 1)      As String
Global gDBDirMrkt(0 To gcMaxDB - 1)     As String
Global gDBAirServer(0 To gcMaxDB - 1)   As String
Global gDBServerMode(0 To gcMaxDB - 1)  As Integer  '1=Odyssey, 2=Warehouse
Global gDBDefault                       As Integer  'Default to highlight
Global gDBCount                         As Integer
Global gDBIdx                           As Integer  'Points to selected db

Global gJSDB                As ADODB.Connection 'Job scheduler
Global gSTDB                As ADODB.Connection 'Spacetrack
Global gDB                  As ADODB.Connection 'Odyssey connection being used
Global gTrustedConnection   As Integer

Global gCONNECTED           As Integer 'Flag if User is currenctly connected to the DB
Global gCONSTMT             As String  'ConnectionString used to Connect to Crystal Reports
Global Const gcMaxDefRECSET As Long = 7 '7 Recordset are available to open.
Global RECSET(0 To gcMaxDefRECSET - 1) As ADODB.Recordset
        
'Vars set in SQL connect form
Global gDBCopyUsr           As String
Global gDBCopyPwd           As String
Global gDBCopyTrusted       As Boolean
Global gDBCopyOk            As Boolean

Global gEmail               As String   'User's email address
Global gCoID                As Integer  'Default Company ID
Global gOffID               As Integer  'Default Operating Company/Office ID
Global gDeptID              As Integer  'Default Department ID
Global gSecureCode          As String   'Users Security Code
Global gCoLOGO              As String   'Company Logo image that appears on frmMain, file must exist in same directory as .exe
Global Const gFax           As String _
        = "<fax@aptours.com>"           'Fax address
Global gNEWNOTE             As Integer

'directories
Global gHLPDIR              As String
Global gDOCDIR              As String
Global gEDOCDIR              As String
Global gRPTDIR              As String
Global gHLPFLE              As String
Global gWORKDIR             As String
Global gWEBDIR              As String
Global gMRKTDIR             As String

'Air Constants
Global gAirServer               As String
Global gAIRServerPort           As String
Global gAIRServer_LIVE          As String
Global gAIRServer_TEST          As String
Global gAIRServer_DEV           As String

'Air Server Constants from old acct application
Global Const gAirReference = "RESNO"
Global Const gAirServPort = "2500"
Global Const gAirServTime = "60"

'default pathname to graphics folder, and actual pathname
Global Const gc_DefGraphicsFolder As String = _
        "\\hamdc2\live$\odyssey\graphics\"
Global gGraphicsFolder          As String

'identifies if and what type of changes were made to data entry screens
Global gCHANGE As Integer                       'Flag if Data has been Changed
Global gCHANGEITEM As Integer                   'Flag if Data has been Changed
Global gMODIFY As Integer                       'Flag if Data to be Modified
Global gMODIFY2 As Integer                      'Flag if Data to be Modified
Global gSAVEAS As Integer                       'Flag if user clicked Save As instead of Save
Global gMODIFYITEM As Integer                   'Flag if Data has been Changed
Global gCHANGEPACKAGE As Integer                'Flag if Data has been Changed
Global gDETAILMOD As Integer                    'Flag if Data has been Changed
Global gCANCEL As Boolean                       'Flag if previous popup was cancelled
Global gCrystalDebugMode    As Boolean

'database constants
Global gUSRName             As String
Global gUSRPassword         As String
Global gUSRID               As String
Global gCurr                As String
Global gUsrUid              As String

Global Const gDefaultPassword = "Welcome2APT!"
Global Const gOdysseyGuestLogin = "OdysseyGuestAccountUser"
Global Const gOdysseyGuestPassword = "@qazwsxedc123!"
Global Const gOdysseyStandardLogin = "OdysseyStandardAccountUser"
Global Const gOdysseyStandardPassword = "@qazwsxedc123!"

Global gPasswordEncryptionPhrase As String      'Odyssey Encryption Phrase for passwords
Global gDBSvrName As String                     'IP address of SQL server
Global gDBName As String                        'Name of Database
Global gLocalServer As String                   'NT Server name where the attachments will reside
Global gWebAddress As String                    'Web server address
Global gWEBHOTELDIR As String                   'Web directory of Hotel pages
Global gWEBCONTRACT As String                   'Web page for exporting contract prices
Global gATTACHDIR As String                     'Attachment directory for Messages

'id SQL database interactions
Global Const QUERY          As Integer = 1
Global Const TRANSACTION    As Integer = 2
Global Const STOREDPROC     As Integer = 3

'Formatting Constants
Global Const gDateFmt = "d MMM yyyy"            'Date Format for All date values
Global Const gDateFmtLng = "d MMM yyyy HH:MM"            'Date Format for All date values

'Printer Name/Port/Driver for Fax
Global Const gFaxPrinter = "FAXmaker"           'In order to print to a fax printer
Global Const gFaxDriver = "FAXmaker"            'You must set the Printer, Driver, and Port
Global Const gFaxPort = "GFI"                   'before printing.

'Default Accounting user settings
Global gARJour      As String   'Default Receivable Journal
Global gARPayment   As String   'Default Account for apply_to=B
Global gARResNot    As String   'Default Account for apply_to=B and transaction_type = N
Global gARSupRef    As String   'Default Account for apply_to=B and transaction_type = RS
Global gAROpen      As String   'Default Account for apply_to=T
Global gARCurr      As String   'Default AR Currency

Global gAPJour      As String   'Default Payable Journal
Global gAPCostBM    As String   'Default Account for apply_to=B, transaction_type=P; Before Month End Closing
Global gAPCostAM    As String   'Default Account for apply_to=B, transaction_type=P; After Month End Closing
Global gAPRefund    As String   'Default Account for apply_to=B, transaction_type=R
Global gAPResNot    As String   'Default account for apply_to=B, transaction_type=N;
Global gAPPayment   As String
Global gAPCurr      As String   'Default AR Currency

Global gDSBJour     As String   'Default Disbursement Journal
Global gDSBCost     As String   'Default Account for apply_to=B, transaction_type=P
Global gDSBRefund   As String   'Default Account for apply_to=B, transaction_type=R
Global gDSBOpen     As String   'Default Account for apply_to=T
Global gDSBCurr     As String   'Default AR Currency

Global gFirstTierIndex As Integer


'TYPE used when calling values from fit_trip_detail_supplier
Public Type itemType
    item_id As Integer
    trip_id As Long
    detail_date As Date
    supplier_type As Integer
    package_id As Long
    contract_id As Long
    supplier_id As Long
    guest_config_id As Integer
    room_type_id As Integer
    code1 As Integer
    room_id As Integer
    no_days As Integer
    cost As Currency
    price As Currency
    invoice As Integer
    voucher As Integer
    allot_id As String
    pool_quantity As Integer
    comments As String
    commission As Single
    non_comm As Single
    creator_id As String
    creation_date As Date
    cstat As String
    share_id As Long
    cnf_status As String
    inv_type As String
    rep_release As Integer
    cabinID As Integer
    office_id As Integer
    department_id As Integer
End Type

'Used in accounting modules
Public Type refType
    cust_sup As String      'C=customer/S=supplier
    cust_sup_id As Long     'id #
    Name As String
    address_1 As String
    address_2 As String
    address_3 As String
    address_4 As String
End Type
Global trans_ref As refType
' APP-316 KT 29/8/14 - Accounts to be able to Open a particular Res# only when month is closed
Global arrOpenReservations() As Long
