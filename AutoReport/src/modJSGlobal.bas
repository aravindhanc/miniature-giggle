Attribute VB_Name = "modJSGlobal"
Option Explicit

Global iqRS                         As ADODB.Recordset
Global iqCount                      As Long
Global xqRS                         As ADODB.Recordset
Global xqCount                      As Long

Global Const gcGridTimeFmt              As String = "hh:mm:ss ddmmmyy"
Global gChgStartTime                    As Date 'Passed from form
Global gChgJobPriority                  As Long

Global Const maxQ                       As Integer = 128
Global triggerCount(0 To maxQ - 1)      As Long 'Count of time cycles
Global triggerInterval(0 To maxQ - 1)   As Long




