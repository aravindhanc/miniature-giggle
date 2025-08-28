Attribute VB_Name = "modSecuritySubMain"
Option Explicit

Sub Main()

    Dim f       As frmLogin

    secLogonName = GetNTLogonName() 'Default to the logon
                                    'name
    gWordApp_Set = False
    gExcelApp_Set = False
    gOpenExcelApp_Set = False
    gGraphicsFolder = gc_DefGraphicsFolder
    gAskAddMenuQuest = False
    gCrystalDebugMode = False
    gAskAddMenuQuestAgain = False
    gShowDialog = True
    
    GV_PaxSearchWidth(0) = 2565
    GV_PaxSearchWidth(1) = 960
    GV_PaxSearchWidth(2) = 1140
    GV_PaxSearchWidth(3) = 990
    GV_PaxSearchWidth(4) = 840
    GV_PaxSearchWidth(5) = 990
    
    Set f = New frmLogin
    With f
        LoadVBForm f
        f.txtUsr = secLogonName
        f.Show
    End With
    
End Sub

