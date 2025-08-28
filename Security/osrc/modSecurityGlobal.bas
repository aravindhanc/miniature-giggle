Attribute VB_Name = "modSecurityGlobal"
Option Explicit

Global DB               As adodb.Connection
'Global gDBName          As String
Global gConn            As String

'   User logon info
Global secLogonName                     As String
Global secUsrFirstName                  As String
Global secUsrLastName                   As String
Global secUsrFullName                   As String
Global secUsrAdmin                      As Boolean

'   User privileges by group
Global Const maxUPGroups                    As Long = 128
Global numUPGroups                          As Long
Global upGroupID(0 To maxUPGroups - 1)      As Long
Global upReadAccess(0 To maxUPGroups - 1)   As Boolean
Global upModifyAccess(0 To maxUPGroups - 1) As Boolean
Global upDeleteAccess(0 To maxUPGroups - 1) As Boolean
Global upAdminPriv(0 To maxUPGroups - 1)    As Boolean

'Other stuff

Global defMenuImage    As Integer  'Default image for tree view
'default pathname to graphics folder, and actual pathname
Global Const gc_DefGraphicsFolder As String = _
        "c:\data\odyssey\common\graphics\"
Global gGraphicsFolder          As String

Global gSelected_MenuDef    As Long 'Selected from select item list
Global lvMenOptWidth        As Long
Global gAskAddMenuQuest     As Boolean  'ask quest to add each item
Global gAskAddMenuQuestAgain As Boolean  'ask question again

