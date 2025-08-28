Attribute VB_Name = "modSecuritySubMain"
Option Explicit

Sub Main()

    gDBName = "ODW"
    secLogonName = GetNTLogonName()
    gGraphicsFolder = gc_DefGraphicsFolder
    InitGlobDB
    gAskAddMenuQuest = True
    gAskAddMenuQuestAgain = True
    mdiSecMenuMaint.Show
    If Not StartUpApp(secLogonName) Then
        MsgBox "Error starting application"
    End If
    
End Sub

