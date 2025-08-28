Attribute VB_Name = "modCreateProcessGlobal"
Option Explicit

Global Const GCPC_maxQ                          As Long = 128   'Max queues
Global Const GCPC_maxS                          As Long = 128   'Max streams
Global GCP_numQ                                 As Long

Global gCP_maxSons(0 To GCPC_maxQ - 1)          As Long         'Max sons in queue
Global gCP_numSons(0 To GCPC_maxQ - 1)          As Long         'Num sons in queue
Global gCP_queueID(0 To GCPC_maxQ - 1)                          As Long
Global gCP_queueName(0 To GCPC_maxQ - 1)                        As String

Global gCP_lhProcess(0 To GCPC_maxQ - 1, 0 To GCPC_maxS - 1)    As Long
Global gCP_lhThread(0 To GCPC_maxQ - 1, 0 To GCPC_maxS - 1)     As Long
Global gCP_ldwProcessID(0 To GCPC_maxQ - 1, 0 To GCPC_maxS - 1) As Long
Global gCP_ldwThreadID(0 To GCPC_maxQ - 1, 0 To GCPC_maxS - 1)  As Long
Global gCP_strProgN(0 To GCPC_maxQ - 1, 0 To GCPC_maxS - 1)     As String
Global gCP_lJobSeq(0 To GCPC_maxQ - 1, 0 To GCPC_maxS - 1)      As Long
Global gCP_lJobID(0 To GCPC_maxQ - 1, 0 To GCPC_maxS - 1)       As Long
Global gCP_dStarted(0 To GCPC_maxQ - 1, 0 To GCPC_maxS - 1)     As Date
Global gCP_strJobName(0 To GCPC_maxQ - 1, 0 To GCPC_maxS - 1)   As String
