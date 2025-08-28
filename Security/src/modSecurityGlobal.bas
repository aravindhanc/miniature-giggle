Attribute VB_Name = "modSecurityGlobal"
Option Explicit

'   User logon info
Global secLogonUsrUID                   As Long
Global secLogonName                     As String
Global secLogonPWD                      As String
Global secUsrFirstName                  As String
Global secUsrLastName                   As String
Global secUsrFullName                   As String
Global secUsrAdmin                      As Boolean
Global gChangePWD_OK                    As Boolean
Global gNewPassword                     As String

Global gUser_department_ID              As Long
Global gUser_office_ID                  As Long
Global gUser_company_code               As Long
Global gUser_officeDept_Desc            As String

'   User privileges by group
Global Const maxUPGroups                    As Long = 128
Global numUPGroups                          As Long
Global upGroupID(0 To maxUPGroups - 1)      As Long
Global upReadAccess(0 To maxUPGroups - 1)   As Boolean
Global upModifyAccess(0 To maxUPGroups - 1) As Boolean
Global upDeleteAccess(0 To maxUPGroups - 1) As Boolean
Global upAdminPriv(0 To maxUPGroups - 1)    As Boolean

'Other stuff

Global defMenuImage             As Integer  'Default image for tree view
Global gSelected_MenuDef        As Long 'Selected from select item list
Global gAskAddMenuQuest         As Boolean  'ask quest to add each item
Global gAskAddMenuQuestAgain    As Boolean  'ask question again
Global gShowDialog              As Boolean  'Show startup dialog box
Global whQRS                    As ADODB.Recordset
