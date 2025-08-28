VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsFieldSelect"
Attribute VB_GlobalNameSpace = True
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Public Event UseFieldChange()
Public Event FieldNameChange()
Public Event SortTypeChange()
Public Event SortOrderChange()
Public Event FieldActionChange()
Public Event FieldAsChange()
Public Event RowCounterChange()

Public Sub FireControlChange(ctlName As String)
    On Error Resume Next
    Select Case ctlName
         Case "UseField"
             RaiseEvent UseFieldChange
         Case "FieldName"
             RaiseEvent FieldNameChange
         Case "SortType"
             RaiseEvent SortTypeChange
         Case "SortOrder"
             RaiseEvent SortOrderChange
         Case "FieldAction"
             RaiseEvent FieldActionChange
         Case "FieldAs"
             RaiseEvent FieldAsChange
         Case "RowCounter"
             RaiseEvent RowCounterChange
    End Select
End Sub

