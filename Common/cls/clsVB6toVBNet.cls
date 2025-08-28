VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsVB6toVBNet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'
'   Stepping stones for VB6 -> VB.NET conversion
'
Option Explicit
Option Base 0

Public VB6MousePointer As VBRUN.MousePointerConstants

Property Let SetScreenMousePointer(mousePointerType As VBRUN.MousePointerConstants)
    Screen.MousePointer = mousePointerType
End Property
