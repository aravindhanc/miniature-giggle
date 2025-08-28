Attribute VB_Name = "modVB6toVBNET"
'
'   VB6 to VB.Net Stepping stones
'

Option Explicit
Option Base 0

'Frame control changes - Border Style (not same for picture box)
Public Const vb6BorderStyleNone As Integer = 0
Public Const vb6BorderStyleSingle As Integer = 1

'Screen MousePointer - these are using the values of the constants
'normally declared as vbDefault, vbHourglass, etc. otherwise
'a diagnostic will be generated in the .NET conversion
Public Enum VB6MousePointer
    vb6Arrow = 1
    vb6ArrowHourglass = 13
    vb6ArrowQuestion = 14
    vb6CrossHair = 2
    vb6Default = 0
    vb6Hourglass = 11
    vb6Normal = 0
End Enum
Public VB6MousePointer As Long

'Scale mode constants don't exist
Public Enum vb6ScaleModeConstants
    vb6Centimeters = VBRUN.ScaleModeConstants.vbCentimeters
    vb6Characters = VBRUN.ScaleModeConstants.vbCharacters
    vb6ContainerPosition = VBRUN.ScaleModeConstants.vbContainerPosition
    vb6ContainerSize = VBRUN.ScaleModeConstants.vbContainerSize
    vb6Himetric = VBRUN.ScaleModeConstants.vbHimetric
    vb6Inches = VBRUN.ScaleModeConstants.vbInches
    vb6Millimeters = VBRUN.ScaleModeConstants.vbMillimeters
    vb6Pixels = VBRUN.ScaleModeConstants.vbPixels
    vb6Points = VBRUN.ScaleModeConstants.vbPoints
    vb6Twips = VBRUN.ScaleModeConstants.vbTwips
    vb6User = VBRUN.ScaleModeConstants.vbUser
End Enum
Public vb6ScaleModeConstants As Long

'Picture box changes
Public Enum vb6PBoxAlign
    vb6None = 0
    vb6Top = 1
    vb6Bottom = 2
    vb6Left = 3
    vb6Right = 4
End Enum
Public vb6PBoxAlign As Integer

Public Const vb6PBoxAutoSize As Boolean = True
Public Const vb6PBoxAutoNormal As Boolean = False


Public Function GetMousePointer() As VB6MousePointer
    GetMousePointer = Screen.MousePointer
End Function
Public Sub SetMousePointer(mPtr As VB6MousePointer)
    Screen.MousePointer = CInt(mPtr)
End Sub
Public Function vb6IsNull(anyThing As Variant) As Boolean
    vb6IsNull = False
    On Error Resume Next
    If IsNull(anyThing) Then vb6IsNull = True
End Function
'Load statement does not exist in .NET
Public Sub LoadVBForm(frmName As Form)
    On Error GoTo LF_ERR
    Load frmName
    Exit Sub
LF_ERR:
    Ehandler Err.Number, Err.Description
End Sub

'Application object changes
Public Function GetTitleAndVersionString() As String
    GetTitleAndVersionString = GetAppTitle & " (v" & GetAppVersion & ")"
End Function
Public Function GetAppTitle() As String
    GetAppTitle = App.title
End Function
Public Function GetAppVersion() As String
    GetAppVersion = App.Major & "." & App.Minor & "." & App.Revision
End Function
Public Function GetAppComments() As String
    GetAppComments = App.comments
End Function
Public Function GetAppHelpFile() As String
    GetAppHelpFile = App.HelpFile
End Function
Public Sub SetAppHelpFile(hlpFileName As String)
    App.HelpFile = hlpFileName
End Sub
Public Function GetAppPath() As String
    GetAppPath = App.Path
End Function

'VarPtr, StrPtr, ObjPtr not supported in .NET
Public Function vb6VarPtr(varObject As Variant) As Long
    vb6VarPtr = VarPtr(varObject)
End Function
Public Function vb6StrPtr(strObject As String) As Long
    vb6StrPtr = strPtr(strObject)
End Function
Public Function vb6ObjPtr(ObjObject As Object) As Long
    vb6ObjPtr = ObjPtr(ObjObject)
End Function
