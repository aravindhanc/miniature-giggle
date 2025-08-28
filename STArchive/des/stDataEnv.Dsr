VERSION 5.00
Begin {C0E45035-5775-11D0-B388-00A0C9055D8E} SpacetrackDE 
   ClientHeight    =   13245
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   22485
   _ExtentX        =   39661
   _ExtentY        =   23363
   FolderFlags     =   7
   TypeLibGuid     =   "{D68ECF48-895B-11D4-A720-000000000000}"
   TypeInfoGuid    =   "{D68ECF49-895B-11D4-A720-000000000000}"
   TypeInfoCookie  =   0
   Version         =   4
   NumConnections  =   1
   BeginProperty Connection1 
      ConnectionName  =   "Spacetrack"
      ConnDispId      =   1424
      SourceOfData    =   3
      ConnectionSource=   "Provider=MSDASQL.1;Persist Security Info=False;Data Source=Spacetrack"
      Expanded        =   -1  'True
      IsSQL           =   -1  'True
      QuoteChar       =   34
      SeparatorChar   =   46
   EndProperty
   NumRecordsets   =   8
   BeginProperty Recordset1 
      CommandName     =   "TrialBal"
      CommDispId      =   1444
      RsDispId        =   1447
      CommandText     =   "dbo.sp_TrialBalanceHDR"
      ActiveConnectionName=   "Spacetrack"
      CallSyntax      =   "{? = CALL dbo.sp_TrialBalanceHDR }"
      IsRSReturning   =   -1  'True
      NumFields       =   3
      BeginProperty Field1 
         Precision       =   0
         Size            =   2
         Scale           =   0
         Type            =   202
         Name            =   "acctclass"
         Caption         =   "acctclass"
      EndProperty
      BeginProperty Field2 
         Precision       =   0
         Size            =   50
         Scale           =   0
         Type            =   202
         Name            =   "AcctClassName"
         Caption         =   "AcctClassName"
      EndProperty
      BeginProperty Field3 
         Precision       =   0
         Size            =   103
         Scale           =   0
         Type            =   202
         Name            =   "ClassFmt"
         Caption         =   "ClassFmt"
      EndProperty
      NumGroups       =   0
      ParamCount      =   1
      BeginProperty P1 
         RealName        =   "@RETURN_VALUE"
         Direction       =   4
         Precision       =   10
         Scale           =   0
         Size            =   0
         DataType        =   3
         HostType        =   3
         Required        =   0   'False
      EndProperty
      RelationCount   =   0
      AggregateCount  =   0
   EndProperty
   BeginProperty Recordset2 
      CommandName     =   "TrialBalDet"
      CommDispId      =   -1
      RsDispId        =   -1
      CommandText     =   "dbo.sp_TrialBalance"
      ActiveConnectionName=   "Spacetrack"
      CallSyntax      =   "{? = CALL dbo.sp_TrialBalance }"
      RelateToParent  =   -1  'True
      ParentCommandName=   "TrialBal"
      IsRSReturning   =   -1  'True
      NumFields       =   13
      BeginProperty Field1 
         Precision       =   0
         Size            =   3
         Scale           =   0
         Type            =   202
         Name            =   "coycode"
         Caption         =   "coycode"
      EndProperty
      BeginProperty Field2 
         Precision       =   0
         Size            =   50
         Scale           =   0
         Type            =   202
         Name            =   "coyname"
         Caption         =   "coyname"
      EndProperty
      BeginProperty Field3 
         Precision       =   0
         Size            =   2
         Scale           =   0
         Type            =   202
         Name            =   "acctclass"
         Caption         =   "acctclass"
      EndProperty
      BeginProperty Field4 
         Precision       =   0
         Size            =   50
         Scale           =   0
         Type            =   202
         Name            =   "acctclassname"
         Caption         =   "acctclassname"
      EndProperty
      BeginProperty Field5 
         Precision       =   0
         Size            =   103
         Scale           =   0
         Type            =   202
         Name            =   "ClassFmt"
         Caption         =   "ClassFmt"
      EndProperty
      BeginProperty Field6 
         Precision       =   0
         Size            =   15
         Scale           =   0
         Type            =   202
         Name            =   "acct"
         Caption         =   "acct"
      EndProperty
      BeginProperty Field7 
         Precision       =   0
         Size            =   50
         Scale           =   0
         Type            =   202
         Name            =   "acctdesc"
         Caption         =   "acctdesc"
      EndProperty
      BeginProperty Field8 
         Precision       =   15
         Size            =   8
         Scale           =   0
         Type            =   5
         Name            =   "DRAmt"
         Caption         =   "DRAmt"
      EndProperty
      BeginProperty Field9 
         Precision       =   15
         Size            =   8
         Scale           =   0
         Type            =   5
         Name            =   "CRAmt"
         Caption         =   "CRAmt"
      EndProperty
      BeginProperty Field10 
         Precision       =   15
         Size            =   8
         Scale           =   0
         Type            =   5
         Name            =   "Bal"
         Caption         =   "Bal"
      EndProperty
      BeginProperty Field11 
         Precision       =   15
         Size            =   8
         Scale           =   0
         Type            =   5
         Name            =   "DRAmtYTD"
         Caption         =   "DRAmtYTD"
      EndProperty
      BeginProperty Field12 
         Precision       =   15
         Size            =   8
         Scale           =   0
         Type            =   5
         Name            =   "CRAmtYTD"
         Caption         =   "CRAmtYTD"
      EndProperty
      BeginProperty Field13 
         Precision       =   15
         Size            =   8
         Scale           =   0
         Type            =   5
         Name            =   "BalYTD"
         Caption         =   "BalYTD"
      EndProperty
      NumGroups       =   0
      ParamCount      =   1
      BeginProperty P1 
         RealName        =   "@RETURN_VALUE"
         Direction       =   4
         Precision       =   10
         Scale           =   0
         Size            =   0
         DataType        =   3
         HostType        =   3
         Required        =   0   'False
      EndProperty
      RelationCount   =   1
      BeginProperty Relation1 
         ParentField     =   "acctclass"
         ChildField      =   "acctclass"
         ParentType      =   0
         ChildType       =   0
      EndProperty
      AggregateCount  =   0
   EndProperty
   BeginProperty Recordset3 
      CommandName     =   "TBal"
      CommDispId      =   1448
      RsDispId        =   1452
      CommandText     =   "dbo.vw_TrialBalanceHDR"
      ActiveConnectionName=   "Spacetrack"
      CommandType     =   2
      dbObjectType    =   2
      IsRSReturning   =   -1  'True
      NumFields       =   3
      BeginProperty Field1 
         Precision       =   0
         Size            =   2
         Scale           =   0
         Type            =   202
         Name            =   "acctclass"
         Caption         =   "acctclass"
      EndProperty
      BeginProperty Field2 
         Precision       =   0
         Size            =   50
         Scale           =   0
         Type            =   202
         Name            =   "AcctClassName"
         Caption         =   "AcctClassName"
      EndProperty
      BeginProperty Field3 
         Precision       =   0
         Size            =   103
         Scale           =   0
         Type            =   202
         Name            =   "ClassFmt"
         Caption         =   "ClassFmt"
      EndProperty
      NumGroups       =   0
      ParamCount      =   0
      RelationCount   =   0
      AggregateCount  =   0
   EndProperty
   BeginProperty Recordset4 
      CommandName     =   "TBalDet"
      CommDispId      =   -1
      RsDispId        =   -1
      CommandText     =   "dbo.vw_TrialBalance"
      ActiveConnectionName=   "Spacetrack"
      CommandType     =   2
      dbObjectType    =   2
      RelateToParent  =   -1  'True
      ParentCommandName=   "TBal"
      IsRSReturning   =   -1  'True
      NumFields       =   13
      BeginProperty Field1 
         Precision       =   0
         Size            =   3
         Scale           =   0
         Type            =   202
         Name            =   "coycode"
         Caption         =   "coycode"
      EndProperty
      BeginProperty Field2 
         Precision       =   0
         Size            =   50
         Scale           =   0
         Type            =   202
         Name            =   "coyname"
         Caption         =   "coyname"
      EndProperty
      BeginProperty Field3 
         Precision       =   0
         Size            =   2
         Scale           =   0
         Type            =   202
         Name            =   "acctclass"
         Caption         =   "acctclass"
      EndProperty
      BeginProperty Field4 
         Precision       =   0
         Size            =   50
         Scale           =   0
         Type            =   202
         Name            =   "acctclassname"
         Caption         =   "acctclassname"
      EndProperty
      BeginProperty Field5 
         Precision       =   0
         Size            =   103
         Scale           =   0
         Type            =   202
         Name            =   "ClassFmt"
         Caption         =   "ClassFmt"
      EndProperty
      BeginProperty Field6 
         Precision       =   0
         Size            =   15
         Scale           =   0
         Type            =   202
         Name            =   "acct"
         Caption         =   "acct"
      EndProperty
      BeginProperty Field7 
         Precision       =   0
         Size            =   50
         Scale           =   0
         Type            =   202
         Name            =   "acctdesc"
         Caption         =   "acctdesc"
      EndProperty
      BeginProperty Field8 
         Precision       =   15
         Size            =   8
         Scale           =   0
         Type            =   5
         Name            =   "DRAmt"
         Caption         =   "DRAmt"
      EndProperty
      BeginProperty Field9 
         Precision       =   15
         Size            =   8
         Scale           =   0
         Type            =   5
         Name            =   "CRAmt"
         Caption         =   "CRAmt"
      EndProperty
      BeginProperty Field10 
         Precision       =   15
         Size            =   8
         Scale           =   0
         Type            =   5
         Name            =   "Bal"
         Caption         =   "Bal"
      EndProperty
      BeginProperty Field11 
         Precision       =   15
         Size            =   8
         Scale           =   0
         Type            =   5
         Name            =   "DRAmtYTD"
         Caption         =   "DRAmtYTD"
      EndProperty
      BeginProperty Field12 
         Precision       =   15
         Size            =   8
         Scale           =   0
         Type            =   5
         Name            =   "CRAmtYTD"
         Caption         =   "CRAmtYTD"
      EndProperty
      BeginProperty Field13 
         Precision       =   15
         Size            =   8
         Scale           =   0
         Type            =   5
         Name            =   "BalYTD"
         Caption         =   "BalYTD"
      EndProperty
      NumGroups       =   0
      ParamCount      =   0
      RelationCount   =   1
      BeginProperty Relation1 
         ParentField     =   "acctclass"
         ChildField      =   "acctclass"
         ParentType      =   0
         ChildType       =   0
      EndProperty
      AggregateCount  =   0
   EndProperty
   BeginProperty Recordset5 
      CommandName     =   "CREnq"
      CommDispId      =   1453
      RsDispId        =   1457
      CommandText     =   $"stDataEnv.dsx":0000
      ActiveConnectionName=   "Spacetrack"
      CommandType     =   1
      IsRSReturning   =   -1  'True
      NumFields       =   11
      BeginProperty Field1 
         Precision       =   0
         Size            =   6
         Scale           =   0
         Type            =   202
         Name            =   "Entry#"
         Caption         =   "Entry#"
      EndProperty
      BeginProperty Field2 
         Precision       =   23
         Size            =   16
         Scale           =   3
         Type            =   135
         Name            =   "InvcDate"
         Caption         =   "InvcDate"
      EndProperty
      BeginProperty Field3 
         Precision       =   0
         Size            =   10
         Scale           =   0
         Type            =   202
         Name            =   "Invoice"
         Caption         =   "Invoice"
      EndProperty
      BeginProperty Field4 
         Precision       =   0
         Size            =   6
         Scale           =   0
         Type            =   202
         Name            =   "PoNum"
         Caption         =   "PoNum"
      EndProperty
      BeginProperty Field5 
         Precision       =   0
         Size            =   3
         Scale           =   0
         Type            =   202
         Name            =   "Curr"
         Caption         =   "Curr"
      EndProperty
      BeginProperty Field6 
         Precision       =   0
         Size            =   50
         Scale           =   0
         Type            =   202
         Name            =   "Comment"
         Caption         =   "Comment"
      EndProperty
      BeginProperty Field7 
         Precision       =   15
         Size            =   8
         Scale           =   0
         Type            =   5
         Name            =   "Paid"
         Caption         =   "Paid"
      EndProperty
      BeginProperty Field8 
         Precision       =   23
         Size            =   16
         Scale           =   3
         Type            =   135
         Name            =   "PayDate"
         Caption         =   "PayDate"
      EndProperty
      BeginProperty Field9 
         Precision       =   0
         Size            =   6
         Scale           =   0
         Type            =   202
         Name            =   "Cheque"
         Caption         =   "Cheque"
      EndProperty
      BeginProperty Field10 
         Precision       =   15
         Size            =   8
         Scale           =   0
         Type            =   5
         Name            =   "Exchg"
         Caption         =   "Exchg"
      EndProperty
      BeginProperty Field11 
         Precision       =   0
         Size            =   50
         Scale           =   0
         Type            =   202
         Name            =   "vendorname"
         Caption         =   "vendorname"
      EndProperty
      NumGroups       =   0
      ParamCount      =   0
      RelationCount   =   0
      AggregateCount  =   0
   EndProperty
   BeginProperty Recordset6 
      CommandName     =   "AREnq"
      CommDispId      =   1458
      RsDispId        =   1473
      CommandText     =   $"stDataEnv.dsx":0121
      ActiveConnectionName=   "Spacetrack"
      CommandType     =   1
      Expanded        =   -1  'True
      IsRSReturning   =   -1  'True
      NumFields       =   7
      BeginProperty Field1 
         Precision       =   23
         Size            =   16
         Scale           =   3
         Type            =   135
         Name            =   "TrxDate"
         Caption         =   "TrxDate"
      EndProperty
      BeginProperty Field2 
         Precision       =   0
         Size            =   8
         Scale           =   0
         Type            =   202
         Name            =   "InvcNum"
         Caption         =   "InvcNum"
      EndProperty
      BeginProperty Field3 
         Precision       =   0
         Size            =   10
         Scale           =   0
         Type            =   202
         Name            =   "sref"
         Caption         =   "sref"
      EndProperty
      BeginProperty Field4 
         Precision       =   0
         Size            =   2
         Scale           =   0
         Type            =   202
         Name            =   "TrxType"
         Caption         =   "TrxType"
      EndProperty
      BeginProperty Field5 
         Precision       =   0
         Size            =   50
         Scale           =   0
         Type            =   202
         Name            =   "Description"
         Caption         =   "Description"
      EndProperty
      BeginProperty Field6 
         Precision       =   15
         Size            =   8
         Scale           =   0
         Type            =   5
         Name            =   "Amount"
         Caption         =   "Amount"
      EndProperty
      BeginProperty Field7 
         Precision       =   0
         Size            =   3
         Scale           =   0
         Type            =   202
         Name            =   "Curr"
         Caption         =   "Curr"
      EndProperty
      NumGroups       =   0
      ParamCount      =   0
      RelationCount   =   0
      AggregateCount  =   0
   EndProperty
   BeginProperty Recordset7 
      CommandName     =   "InvcEnq"
      CommDispId      =   1463
      RsDispId        =   1474
      CommandText     =   $"stDataEnv.dsx":022E
      ActiveConnectionName=   "Spacetrack"
      CommandType     =   1
      Expanded        =   -1  'True
      IsRSReturning   =   -1  'True
      NumFields       =   11
      BeginProperty Field1 
         Precision       =   23
         Size            =   16
         Scale           =   3
         Type            =   135
         Name            =   "TrxDate"
         Caption         =   "TrxDate"
      EndProperty
      BeginProperty Field2 
         Precision       =   0
         Size            =   8
         Scale           =   0
         Type            =   202
         Name            =   "InvcNum"
         Caption         =   "InvcNum"
      EndProperty
      BeginProperty Field3 
         Precision       =   0
         Size            =   10
         Scale           =   0
         Type            =   202
         Name            =   "sref"
         Caption         =   "sref"
      EndProperty
      BeginProperty Field4 
         Precision       =   0
         Size            =   2
         Scale           =   0
         Type            =   202
         Name            =   "TrxType"
         Caption         =   "TrxType"
      EndProperty
      BeginProperty Field5 
         Precision       =   0
         Size            =   50
         Scale           =   0
         Type            =   202
         Name            =   "Description"
         Caption         =   "Description"
      EndProperty
      BeginProperty Field6 
         Precision       =   15
         Size            =   8
         Scale           =   0
         Type            =   5
         Name            =   "Amount"
         Caption         =   "Amount"
      EndProperty
      BeginProperty Field7 
         Precision       =   0
         Size            =   3
         Scale           =   0
         Type            =   202
         Name            =   "Curr"
         Caption         =   "Curr"
      EndProperty
      BeginProperty Field8 
         Precision       =   0
         Size            =   3
         Scale           =   0
         Type            =   202
         Name            =   "coycode"
         Caption         =   "coycode"
      EndProperty
      BeginProperty Field9 
         Precision       =   0
         Size            =   10
         Scale           =   0
         Type            =   202
         Name            =   "custnum"
         Caption         =   "custnum"
      EndProperty
      BeginProperty Field10 
         Precision       =   0
         Size            =   30
         Scale           =   0
         Type            =   202
         Name            =   "custName"
         Caption         =   "custName"
      EndProperty
      BeginProperty Field11 
         Precision       =   0
         Size            =   49
         Scale           =   0
         Type            =   202
         Name            =   "Customer"
         Caption         =   "Customer"
      EndProperty
      NumGroups       =   0
      ParamCount      =   0
      RelationCount   =   0
      AggregateCount  =   0
   EndProperty
   BeginProperty Recordset8 
      CommandName     =   "GLEnq"
      CommDispId      =   1468
      RsDispId        =   1472
      CommandText     =   $"stDataEnv.dsx":0370
      ActiveConnectionName=   "Spacetrack"
      CommandType     =   1
      IsRSReturning   =   -1  'True
      NumFields       =   12
      BeginProperty Field1 
         Precision       =   0
         Size            =   3
         Scale           =   0
         Type            =   202
         Name            =   "CoyCode"
         Caption         =   "CoyCode"
      EndProperty
      BeginProperty Field2 
         Precision       =   0
         Size            =   3
         Scale           =   0
         Type            =   202
         Name            =   "FinYR"
         Caption         =   "FinYR"
      EndProperty
      BeginProperty Field3 
         Precision       =   0
         Size            =   15
         Scale           =   0
         Type            =   202
         Name            =   "Acct"
         Caption         =   "Acct"
      EndProperty
      BeginProperty Field4 
         Precision       =   23
         Size            =   16
         Scale           =   3
         Type            =   135
         Name            =   "JnlDate"
         Caption         =   "JnlDate"
      EndProperty
      BeginProperty Field5 
         Precision       =   15
         Size            =   8
         Scale           =   0
         Type            =   5
         Name            =   "DrAmt"
         Caption         =   "DrAmt"
      EndProperty
      BeginProperty Field6 
         Precision       =   15
         Size            =   8
         Scale           =   0
         Type            =   5
         Name            =   "CrAmt"
         Caption         =   "CrAmt"
      EndProperty
      BeginProperty Field7 
         Precision       =   0
         Size            =   30
         Scale           =   0
         Type            =   202
         Name            =   "JnlID"
         Caption         =   "JnlID"
      EndProperty
      BeginProperty Field8 
         Precision       =   0
         Size            =   255
         Scale           =   0
         Type            =   202
         Name            =   "TrxRef"
         Caption         =   "TrxRef"
      EndProperty
      BeginProperty Field9 
         Precision       =   0
         Size            =   30
         Scale           =   0
         Type            =   202
         Name            =   "TrxSource"
         Caption         =   "TrxSource"
      EndProperty
      BeginProperty Field10 
         Precision       =   0
         Size            =   20
         Scale           =   0
         Type            =   202
         Name            =   "JobCode"
         Caption         =   "JobCode"
      EndProperty
      BeginProperty Field11 
         Precision       =   23
         Size            =   16
         Scale           =   3
         Type            =   135
         Name            =   "JnlTimeStamp"
         Caption         =   "JnlTimeStamp"
      EndProperty
      BeginProperty Field12 
         Precision       =   10
         Size            =   4
         Scale           =   0
         Type            =   3
         Name            =   "UniqueID"
         Caption         =   "UniqueID"
      EndProperty
      NumGroups       =   0
      ParamCount      =   0
      RelationCount   =   0
      AggregateCount  =   0
   EndProperty
End
Attribute VB_Name = "SpacetrackDE"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub DataEnvironment_Initialize()
    Dim b   As Boolean
    'b = SetDataEnv
End Sub
Private Function UnpackDSN(connStr As String) As String
    
    Dim i       As Integer
    Dim x       As String
    
    UnpackDSN = ""
    i = InStr(1, connStr, "DSN=")
    If i > 0 Then
        x = Right$(connStr, Len(connStr) - (i + 3))
        i = InStr(1, x, ";")
        If i < 1 Then
            UnpackDSN = x
        Else
            UnpackDSN = Left$(x, i - 1)
        End If
    End If
    
End Function
