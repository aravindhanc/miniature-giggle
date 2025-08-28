VERSION 5.00
Begin VB.UserControl ctlSecUserPrivs 
   ClientHeight    =   330
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   7605
   ScaleHeight     =   330
   ScaleWidth      =   7605
   ToolboxBitmap   =   "ctlSecUserPrivs.ctx":0000
   Begin VB.CheckBox chkDelete 
      Caption         =   "Delete?"
      Height          =   255
      Left            =   6480
      TabIndex        =   5
      Top             =   0
      Width           =   975
   End
   Begin VB.CheckBox chkModify 
      Caption         =   "Modify?"
      Height          =   255
      Left            =   5280
      TabIndex        =   4
      Top             =   0
      Width           =   1095
   End
   Begin VB.CheckBox chkRead 
      Caption         =   "Read?"
      Height          =   255
      Left            =   4200
      TabIndex        =   3
      Top             =   0
      Width           =   975
   End
   Begin VB.CheckBox chkUse 
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   0
      Width           =   255
   End
   Begin VB.TextBox txtID 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.TextBox txtGroup 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
      Enabled         =   0   'False
      Height          =   285
      Left            =   480
      Locked          =   -1  'True
      TabIndex        =   0
      Top             =   0
      Width           =   3615
   End
End
Attribute VB_Name = "ctlSecUserPrivs"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Dim eventsObj       As New clsSecUserPrivs

Public Property Get Events() As clsSecUserPrivs
    Set Events = eventsObj ' returns the class object reference
End Property
Property Let GroupName(grpName As String)
    txtGroup.Text = grpName
End Property
Property Get GroupName() As String
Attribute GroupName.VB_MemberFlags = "1014"
    GroupName = txtGroup.Text
End Property
Property Let ReadFlag(optVal As Boolean)
    chkRead.Value = BoolToInt(optVal)
End Property
Property Get ReadFlag() As Boolean
Attribute ReadFlag.VB_MemberFlags = "1014"
    ReadFlag = IntToBool(chkRead.Value)
End Property
Property Let ModifyFlag(optVal As Boolean)
    chkModify.Value = BoolToInt(optVal)
End Property
Property Get ModifyFlag() As Boolean
Attribute ModifyFlag.VB_MemberFlags = "1014"
    ModifyFlag = IntToBool(chkModify.Value)
End Property
Property Let DeleteFlag(optVal As Boolean)
    chkDelete.Value = BoolToInt(optVal)
End Property
Property Get DeleteFlag() As Boolean
Attribute DeleteFlag.VB_MemberFlags = "1014"
    DeleteFlag = IntToBool(chkDelete.Value)
End Property
Property Let GroupID(grpID As Long)
    txtID.Text = grpID
End Property
Property Get GroupID() As Long
Attribute GroupID.VB_MemberFlags = "1014"
    GroupID = txtID.Text
End Property
Property Let UseGroup(useGrp As Boolean)
    chkUse.Value = BoolToInt(useGrp)
End Property
Property Get UseGroup() As Boolean
Attribute UseGroup.VB_MemberFlags = "1014"
    UseGroup = IntToBool(chkUse.Value)
End Property


'==========================================

Private Sub chkUse_Click()
    PropertyChanged "UseGroup"
    eventsObj.FireControlChange "UseGroup"
End Sub
Private Sub chkRead_Click()
    PropertyChanged "ReadFlag"
    eventsObj.FireControlChange "ReadFlag"
End Sub
Private Sub chkModify_Click()
    PropertyChanged "ModifyFlag"
    eventsObj.FireControlChange "ModifyFlag"
End Sub
Private Sub chkDelete_Click()
    PropertyChanged "DeleteFlag"
    eventsObj.FireControlChange "DeleteFlag"
End Sub
Private Sub txtGroup_Change()
    PropertyChanged "GroupName"
    eventsObj.FireControlChange "GroupName"
End Sub
Private Sub txtID_Change()
    PropertyChanged "GroupID"
    eventsObj.FireControlChange "GroupID"
End Sub
Private Sub UserControl_LostFocus()
    PropertyChanged "UseGroup"
    eventsObj.FireControlChange "UseGroup"
    PropertyChanged "GroupName"
    eventsObj.FireControlChange "GroupName"
    PropertyChanged "GroupID"
    eventsObj.FireControlChange "GroupID"
    PropertyChanged "ReadFlag"
    eventsObj.FireControlChange "ReadFlag"
    PropertyChanged "ModifyFlag"
    eventsObj.FireControlChange "ModifyFlag"
    PropertyChanged "DeleteFlag"
    eventsObj.FireControlChange "DeleteFlag"
End Sub
Private Function IntToBool(intVl As Integer) As Boolean
    If intVl = 1 Then
        IntToBool = True
    Else
        IntToBool = False
    End If
End Function
Private Function BoolToInt(boolVl As Boolean) As Integer
    If boolVl Then
        BoolToInt = 1
    Else
        BoolToInt = 0
    End If
End Function

