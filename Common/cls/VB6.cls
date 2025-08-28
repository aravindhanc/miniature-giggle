VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "VB6"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'
'   Stepping stones for VB6 -> VB.NET conversion
'
Option Explicit
Option Base 0

Enum VB6MousePointer
    vb6Arrow = 1
    vb6ArrowHourglass = 13
    vb6ArrowQuestion = 14
    vb6CrossHair = 2
    vb6Default = 0
    vb6Hourglass = 11
End Enum

Public VB6MousePointer As Long

Public Function GetMousePointer() As VB6MousePointer
    MousePointer = Screen.MousePointer
End Function
Public Sub SetMousePointer(mPtr As VB6MousePointer)
    Screen.MousePointer = CInt(mPtr)
End Sub

