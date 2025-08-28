Attribute VB_Name = "modSTArchiveGlobal"
Option Explicit

Global gUser                            As String
Global gPrivRes                         As Boolean
Global gPrivAcct                        As Boolean
Global gPrivSysMgr                      As Boolean

Global G_BookOffice                     As New Collection

Global Const GCPMaxAge                  As Integer = 5
Global Const GCPMaxTypeTen              As Integer = 4
Global Const GCPMaxType10               As Integer = GCPMaxTypeTen
Global Const GCPMaxAlloc                As Integer = 20
Global Const GCPMaxQty                  As Integer = 20
Global Const GCPMaxAmt                  As Integer = 112

Global GCP                              As String
Global GCPPptr                          As String
Global GCPEffFrom                       As Date
Global GCPType                          As Integer
Global GCPFormat                        As Integer
Global GCPCommCode                      As String
Global GCPCurr                          As String
Global GCPTariff                        As String
Global GCPBitFlags                      As String
Global GCPFareBasis                     As String
Global GCPDesc                          As String
Global GCPAgeB(0 To GCPMaxAge - 1)      As Integer
Global GCPAllocB(0 To GCPMaxAlloc - 1)  As String
Global GCPQtyB(0 To GCPMaxQty - 1)      As Integer
Global GCPAmt(0 To GCPMaxAmt - 1)       As Double



Global G_SearchAgentID          As String
Global G_SearchPCode            As String
Global G_SearchBKNG             As String
Global G_SearchPAX              As Long
Global G_StartDepDate           As Date
Global G_LastName               As String
Global G_TourLike               As String
Global G_AgentID                As String
Global Const GC_PaxSearchCols As Integer = 6      'Passenger name search screen
Global GV_PaxSearchWidth(0 To GC_PaxSearchCols - 1)     As Integer

