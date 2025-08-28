VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsSecUserPrivs"
Attribute VB_GlobalNameSpace = True
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Public Event UseGroupChange()
Public Event GroupIDChange()
Public Event GroupNameChange()
Public Event ReadFlagChange()
Public Event ModifyFlagChange()
Public Event DeleteFlagChange()


Public Sub FireControlChange(ctlName As String)
    On Error Resume Next
    Select Case ctlName
         Case "UseGroup"
             RaiseEvent UseGroupChange
         Case "GroupID"
             RaiseEvent GroupIDChange
         Case "GroupName"
             RaiseEvent GroupNameChange
         Case "ReadFlag"
             RaiseEvent ReadFlagChange
         Case "ModifyFlag"
             RaiseEvent ModifyFlagChange
         Case "DeleteFlag"
             RaiseEvent DeleteFlagChange
    End Select
End Sub



