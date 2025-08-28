VERSION 5.00
Begin VB.UserControl ctlFieldSelect 
   BackColor       =   &H00FFFFFF&
   ClientHeight    =   375
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   7530
   ScaleHeight     =   375
   ScaleWidth      =   7530
   ToolboxBitmap   =   "ctlFieldSelect.ctx":0000
   Begin VB.TextBox txtFld 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H00800000&
      Height          =   315
      Left            =   480
      Locked          =   -1  'True
      TabIndex        =   1
      Text            =   "fld"
      Top             =   0
      Width           =   2055
   End
   Begin VB.TextBox txtRowCount 
      Appearance      =   0  'Flat
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   1800
      TabIndex        =   6
      Text            =   "as"
      Top             =   0
      Visible         =   0   'False
      Width           =   150
   End
   Begin VB.TextBox txtAs 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H00008000&
      Height          =   315
      Left            =   5520
      TabIndex        =   5
      Text            =   "as"
      Top             =   0
      Width           =   1935
   End
   Begin VB.ComboBox cmbFieldAction 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   4440
      TabIndex        =   4
      Text            =   "fld act"
      Top             =   0
      Width           =   975
   End
   Begin VB.ComboBox cmbSortOrder 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   3840
      TabIndex        =   3
      Top             =   0
      Width           =   615
   End
   Begin VB.ComboBox cmbSort 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   2640
      TabIndex        =   2
      Text            =   "sort"
      Top             =   0
      Width           =   1215
   End
   Begin VB.CheckBox chkUse 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Check1"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   255
   End
End
Attribute VB_Name = "ctlFieldSelect"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Dim eventsObj As New clsFieldSelect

Public Enum fldSel_UseField
    selectField = 0
    dontUseField = 1
End Enum
Public Enum fldSel_SortType
    notSorted = 0
    acsending = 1
    descending = 2
End Enum
Public Enum fldSel_FieldAction
    Normal = 0
    Sum_Rows = 1
    Count_Rows = 2
    minimum = 3
    maximum = 4
    average = 5
    dayPart = 6
    monthPart = 7
    yearPart = 8
End Enum

Public fldSel_UseField          As Long
Attribute fldSel_UseField.VB_VarMemberFlags = "400"
Public fldSel_SortType          As Long
Attribute fldSel_SortType.VB_VarMemberFlags = "400"
Public fldSel_FieldAction       As Long
Attribute fldSel_FieldAction.VB_VarMemberFlags = "400"

'========================================================

Public Property Get Events() As clsFieldSelect
    Set Events = eventsObj ' returns the clsFieldsSelect object reference
End Property


Property Let UseField(useIt As fldSel_UseField)
    Dim i   As Integer
    i = CInt(useIt)
    chkUse = i
End Property
Property Get UseField() As fldSel_UseField
Attribute UseField.VB_MemberFlags = "1014"
    UseField = chkUse
End Property
Property Let FieldName(fldName As String)
    txtFld = fldName
    If IsNull(txtAs) Or Len(txtAs) = 0 Then txtAs = txtFld
End Property
Property Get FieldName() As String
Attribute FieldName.VB_MemberFlags = "1014"
    FieldName = txtFld
End Property
Property Let FieldAs(fldAs As String)
    txtAs = fldAs
End Property
Property Get FieldAs() As String
Attribute FieldAs.VB_MemberFlags = "1014"
    FieldAs = txtAs
End Property
Property Let SortType(srtTyp As fldSel_SortType)
    cmbSort.ListIndex = srtTyp
End Property
Property Get SortType() As fldSel_SortType
Attribute SortType.VB_MemberFlags = "1014"
    SortType = cmbSort.ListIndex
End Property
Property Let SortOrder(srtOrder As String)
    cmbSortOrder.ListIndex = CInt(srtOrder)
End Property
Property Get SortOrder() As String
Attribute SortOrder.VB_MemberFlags = "1014"
    SortOrder = cmbSortOrder.ListIndex
End Property
Property Let FieldAction(fact As fldSel_FieldAction)
    cmbFieldAction.ListIndex = fact
End Property
Property Get FieldAction() As fldSel_FieldAction
Attribute FieldAction.VB_MemberFlags = "1014"
    FieldAction = cmbFieldAction.ListIndex
End Property
Property Let RowCounter(numFields As String)
Attribute RowCounter.VB_MemberFlags = "14"
    txtRowCount = cmbSortOrder.ListCount
    LoadSortOrder CLng(numFields)
End Property
Property Get RowCounter() As String
    RowCounter = txtRowCount
End Property
Property Let FieldCount(numFields As String)
Attribute FieldCount.VB_MemberFlags = "1004"
    txtRowCount = cmbSortOrder.ListCount
    LoadSortOrder CLng(numFields)
End Property

'==============================================================

Private Sub chkUse_Click()
    PropertyChanged "UseField"
    eventsObj.FireControlChange "UseField"
End Sub
Private Sub cmbFieldAction_Click()
    PropertyChanged "FieldAction"
    eventsObj.FireControlChange "FieldAction"
    Select Case cmbFieldAction.ListIndex
        Case 0
            txtAs = txtFld
        Case 1
            txtAs = "SumOf" & txtFld
        Case 2
            txtAs = "CountOf" & txtFld
        Case 3
            txtAs = "MinOf" & txtFld
        Case 4
            txtAs = "MaxOf" & txtFld
        Case 5
            txtAs = "AvgOf" & txtFld
    End Select
End Sub
Private Sub cmbSort_Click()
    PropertyChanged "SortType"
    eventsObj.FireControlChange "SortType"
    If cmbSort.ListIndex = 0 Then
        cmbSortOrder.ListIndex = 0
    End If
End Sub
Private Sub cmbSortOrder_Click()
    PropertyChanged "SortOrder"
    eventsObj.FireControlChange "SortOrder"
    If cmbSortOrder.ListIndex = 0 Then
        cmbSort.ListIndex = 0
    Else
        If cmbSort.ListIndex = 0 Then
            cmbSort.ListIndex = 1
        End If
    End If
End Sub
Private Sub txtAs_Change()
    PropertyChanged "FieldAs"
    eventsObj.FireControlChange "FieldAs"
End Sub
Private Sub txtAs_Click()
    txtAs_Change
End Sub
Private Sub txtFld_Change()
    PropertyChanged "FieldName"
    eventsObj.FireControlChange "FieldName"
End Sub
Private Sub txtFld_Click()
    txtFld_Change
End Sub
Private Sub txtRowCount_Change()
    PropertyChanged "RowCounter"
    eventsObj.FireControlChange "RowCounter"
    LoadSortOrder CLng(txtRowCount)
End Sub
Private Sub txtRowCount_Click()
    txtRowCount_Change
End Sub
Private Sub UserControl_Initialize()
    With cmbSort
        .Clear
        .AddItem "Not Sorted"
        .AddItem "Ascending"
        .AddItem "Descending"
    End With
    With cmbFieldAction
        .Clear
        .AddItem "Normal"
        .AddItem "Sum"
        .AddItem "Count"
        .AddItem "Min"
        .AddItem "Max"
        .AddItem "Avg"
        .AddItem "Day"
        .AddItem "Month"
        .AddItem "Year"
    End With
    With cmbSortOrder
        .Clear
        .AddItem 0
    End With
End Sub
Private Sub LoadSortOrder(numRows As Long)
    Dim i   As Long
    With cmbSortOrder
        .Clear
        For i = 0 To numRows
            .AddItem i
        Next i
    End With
End Sub
Private Sub UserControl_LostFocus()
    PropertyChanged "UseField"
    eventsObj.FireControlChange "UseField"
    PropertyChanged "FieldAction"
    eventsObj.FireControlChange "FieldAction"
    PropertyChanged "SortType"
    eventsObj.FireControlChange "SortType"
    PropertyChanged "SortOrder"
    eventsObj.FireControlChange "SortOrder"
    PropertyChanged "FieldAs"
    eventsObj.FireControlChange "FieldAs"
    PropertyChanged "FieldName"
    eventsObj.FireControlChange "FieldName"
    PropertyChanged "RowCounter"
    eventsObj.FireControlChange "RowCounter"
End Sub
