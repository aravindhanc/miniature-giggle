Attribute VB_Name = "modGlobal"
Option Explicit

'-------------------------------------------------
'global class definitions
'data validation class
Global cv                   As New clsValidation
'-------------------------------------------------

Global Const gDBOpen        As Boolean = True
Global gWarehouseDB         As ADODB.Connection 'Warehouse database
Global gWarehouseDBOpen     As Boolean

Global gExcelApp            As excel.application
Global gOpenExcelApp        As excel.application   'Used for viewing workbooks
Global gExcelApp_Set        As Boolean  'Used for creating the workbook
Global gOpenExcelApp_Set    As Boolean
Global gWordApp             As Word.application
Global gWordApp_Set         As Boolean

'Misc values for form to form parameter passing
Global gTempLong            As Long
Global gTempString          As String

'Declarations Crystal and other stuff for Job Scheduler

Global GDSNAME                      As String
Global Const GSTDDeFrmHeight        As Long = 3075
Global Const GSTDDeFrmWidth         As Long = 7125

Global iqRS                             As ADODB.Recordset
Global iqCount                          As Long
Global xqRS                             As ADODB.Recordset
Global xqCount                          As Long

Global Const gcGridTimeFmt              As String = "hh:mm:ss ddmmmyy"
Global gChgStartTime                    As Date 'Passed from form
Global gChgJobPriority                  As Long

Global Const maxQ                       As Integer = 128
Global triggerCount(0 To maxQ - 1)      As Long 'Count of time cycles
Global triggerInterval(0 To maxQ - 1)   As Long

Global Const fax_with_FaxWare       As Integer = 1
Global Const fax_with_FaxMaker      As Integer = 2
Global Const Fax_Method             As Integer = fax_with_FaxMaker

'========================================================
'   Miscellaneous constants
'========================================================
Global Const vALL As String = "[All]"
'========================================================
'   global variables used when cranking up search forms
'========================================================

Global gSearch_CustomerID           As Long
Global gSearch_CustomerName         As String

