VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{5C8CED40-8909-11D0-9483-00A0C91110ED}#1.0#0"; "MSDATREP.OCX"
Begin VB.Form frmSQLQueryWriter 
   Caption         =   "Odyssey Adhoc Query Tool"
   ClientHeight    =   6660
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10620
   Icon            =   "frmSQLQueryWriter.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6660
   ScaleWidth      =   10620
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame frameTabs 
      Caption         =   "6"
      Height          =   5775
      Index           =   6
      Left            =   120
      TabIndex        =   18
      Top             =   240
      Width           =   9855
      Begin MSDataRepeaterLib.DataRepeater DataRepeater1 
         Height          =   4755
         Left            =   360
         TabIndex        =   19
         Top             =   840
         Width           =   7815
         _ExtentX        =   13785
         _ExtentY        =   8387
         _StreamID       =   -1412567295
         _Version        =   393216
         RowIndicator    =   0   'False
         BackColor       =   16777215
         ForeColor       =   128
         BorderStyle     =   0
         Appearance      =   0
         RowDividerStyle =   0
         Caption         =   "Use    FieldName                               Sort                    Order     Action              DisplayName"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty RepeatedControlName {21FC0FC0-1E5C-11D1-A327-00AA00688B10} 
            _StreamID       =   -1412567295
            _Version        =   65536
            Name            =   "fieldSelect.ctlFieldSelect"
         EndProperty
         RepeaterBindings=   7
         BeginProperty RepeaterBinding(0) {7D21A594-FC9B-11D0-A320-00AA00688B10} 
            _StreamID       =   -1412567295
            _Version        =   65536
            PropertyName    =   "FieldAction"
            DataField       =   "FieldAction"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   3081
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty RepeaterBinding(1) {7D21A594-FC9B-11D0-A320-00AA00688B10} 
            _StreamID       =   -1412567295
            _Version        =   65536
            PropertyName    =   "FieldAs"
            DataField       =   "FieldAs"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   3081
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty RepeaterBinding(2) {7D21A594-FC9B-11D0-A320-00AA00688B10} 
            _StreamID       =   -1412567295
            _Version        =   65536
            PropertyName    =   "FieldName"
            DataField       =   "FieldName"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   3081
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty RepeaterBinding(3) {7D21A594-FC9B-11D0-A320-00AA00688B10} 
            _StreamID       =   -1412567295
            _Version        =   65536
            PropertyName    =   "SortType"
            DataField       =   "SortType"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   3081
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty RepeaterBinding(4) {7D21A594-FC9B-11D0-A320-00AA00688B10} 
            _StreamID       =   -1412567295
            _Version        =   65536
            PropertyName    =   "UseField"
            DataField       =   "UseField"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   3081
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty RepeaterBinding(5) {7D21A594-FC9B-11D0-A320-00AA00688B10} 
            _StreamID       =   -1412567295
            _Version        =   65536
            PropertyName    =   "RowCounter"
            DataField       =   "RowCounter"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   3081
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty RepeaterBinding(6) {7D21A594-FC9B-11D0-A320-00AA00688B10} 
            _StreamID       =   -1412567295
            _Version        =   65536
            PropertyName    =   "SortOrder"
            DataField       =   "SortOrder"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   3081
               SubFormatType   =   0
            EndProperty
         EndProperty
      End
      Begin VB.CommandButton cmdRunIt 
         Caption         =   "Excel"
         Height          =   375
         Index           =   3
         Left            =   5160
         TabIndex        =   25
         Top             =   240
         Width           =   735
      End
      Begin VB.TextBox txtODBCTimeout 
         Height          =   285
         Left            =   8520
         Locked          =   -1  'True
         TabIndex        =   42
         Text            =   "300"
         Top             =   240
         Width           =   495
      End
      Begin VB.TextBox txtSQL 
         BackColor       =   &H0000FFFF&
         Height          =   285
         Left            =   3480
         TabIndex        =   32
         Top             =   600
         Visible         =   0   'False
         Width           =   150
      End
      Begin VB.Frame Frame1 
         Caption         =   "Query Type"
         Height          =   615
         Left            =   240
         TabIndex        =   28
         Top             =   120
         Width           =   3135
         Begin VB.OptionButton optQType 
            Caption         =   "Group By"
            Height          =   255
            Index           =   2
            Left            =   2040
            TabIndex        =   31
            Top             =   240
            Width           =   975
         End
         Begin VB.OptionButton optQType 
            Caption         =   "Distinct"
            Height          =   255
            Index           =   1
            Left            =   1080
            TabIndex        =   30
            Top             =   240
            Width           =   855
         End
         Begin VB.OptionButton optQType 
            Caption         =   "Normal"
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   29
            Top             =   240
            Width           =   855
         End
      End
      Begin VB.CommandButton cmdRunIt 
         Caption         =   "SQL"
         Height          =   375
         Index           =   0
         Left            =   3480
         TabIndex        =   22
         ToolTipText     =   "Display the SQL query text"
         Top             =   240
         Width           =   735
      End
      Begin VB.CommandButton cmdRunIt 
         Caption         =   "Save Output"
         Height          =   375
         Index           =   2
         Left            =   6000
         TabIndex        =   27
         Top             =   240
         Width           =   1215
      End
      Begin VB.CommandButton cmdRunIt 
         Caption         =   "Grid"
         Height          =   375
         Index           =   1
         Left            =   4320
         TabIndex        =   24
         ToolTipText     =   "Execute query and show output"
         Top             =   240
         Width           =   735
      End
      Begin MSForms.SpinButton spinODBC 
         Height          =   255
         Left            =   9120
         TabIndex        =   43
         Top             =   240
         Width           =   615
         Size            =   "1085;450"
         Min             =   10
         Max             =   900
         Position        =   10
         SmallChange     =   10
      End
      Begin VB.Label Label1 
         Caption         =   "Timeout (sec)"
         Height          =   255
         Left            =   7440
         TabIndex        =   41
         Top             =   240
         Width           =   1095
      End
   End
   Begin VB.Frame frameTabs 
      Caption         =   "0"
      Height          =   5175
      Index           =   0
      Left            =   240
      TabIndex        =   1
      Top             =   240
      Width           =   8295
      Begin Odyssey.ctlDateRanges ctlDateRanges1 
         Height          =   4095
         Left            =   120
         TabIndex        =   38
         Top             =   840
         Width           =   7935
         _ExtentX        =   13996
         _ExtentY        =   7223
      End
      Begin VB.ComboBox cmbRowset 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404080&
         Height          =   315
         Left            =   1200
         TabIndex        =   23
         Top             =   240
         Width           =   6735
      End
      Begin VB.Line lineDiv 
         X1              =   240
         X2              =   8040
         Y1              =   720
         Y2              =   720
      End
      Begin VB.Label Label2 
         Caption         =   "Rowset"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   5
         Left            =   240
         TabIndex        =   26
         Top             =   240
         Width           =   855
      End
   End
   Begin VB.Frame frameTabs 
      Caption         =   "2"
      Height          =   3735
      Index           =   2
      Left            =   360
      TabIndex        =   3
      Top             =   2040
      Width           =   6255
      Begin Odyssey.ctlGetProdSelections ctlGetProdSelections1 
         Height          =   3135
         Left            =   240
         TabIndex        =   34
         Top             =   360
         Width           =   5895
         _ExtentX        =   10398
         _ExtentY        =   5530
      End
   End
   Begin VB.Frame frameTabs 
      Caption         =   "10"
      Height          =   5295
      Index           =   10
      Left            =   720
      TabIndex        =   44
      Top             =   480
      Width           =   9975
      Begin VB.CommandButton cmdSpecCurrClear 
         Caption         =   "Clear"
         Height          =   285
         Left            =   7200
         TabIndex        =   62
         Top             =   4920
         Width           =   855
      End
      Begin VB.CommandButton cmdSpecCurrSelAll 
         Caption         =   "Select All"
         Height          =   285
         Left            =   8520
         TabIndex        =   61
         Top             =   4920
         Width           =   1215
      End
      Begin VB.ListBox lstSpecCurr 
         ForeColor       =   &H00008000&
         Height          =   4335
         Left            =   7200
         Style           =   1  'Checkbox
         TabIndex        =   60
         Top             =   480
         Width           =   2535
      End
      Begin VB.CommandButton cmdCreatorSelAll 
         Caption         =   "Select All"
         Height          =   285
         Left            =   2400
         TabIndex        =   58
         Top             =   4920
         Width           =   1575
      End
      Begin VB.CommandButton cmdCreatorClearAll 
         Caption         =   "Clear Selections"
         Height          =   285
         Left            =   360
         TabIndex        =   57
         Top             =   4920
         Width           =   1575
      End
      Begin VB.ListBox lstCreator 
         Columns         =   3
         ForeColor       =   &H00800000&
         Height          =   2085
         Left            =   360
         Style           =   1  'Checkbox
         TabIndex        =   56
         Top             =   2640
         Width           =   6735
      End
      Begin VB.TextBox txtPCode 
         Height          =   285
         Left            =   5640
         TabIndex        =   55
         Top             =   1800
         Width           =   1455
      End
      Begin VB.ListBox lstAgentStatus 
         ForeColor       =   &H00000000&
         Height          =   1185
         Left            =   4440
         Style           =   1  'Checkbox
         TabIndex        =   54
         Top             =   480
         Width           =   2655
      End
      Begin VB.ComboBox cmbCurr 
         Height          =   315
         Left            =   360
         TabIndex        =   53
         Top             =   1800
         Width           =   3855
      End
      Begin VB.Frame frameTS 
         Caption         =   "Reservation Type"
         Height          =   855
         Left            =   360
         TabIndex        =   49
         Top             =   240
         Width           =   3855
         Begin VB.OptionButton optBType 
            Caption         =   "Both"
            Height          =   255
            Index           =   2
            Left            =   2760
            TabIndex        =   52
            Top             =   360
            Width           =   975
         End
         Begin VB.OptionButton optBType 
            Caption         =   "Group"
            Height          =   255
            Index           =   1
            Left            =   1560
            TabIndex        =   51
            Top             =   360
            Width           =   975
         End
         Begin VB.OptionButton optBType 
            Caption         =   "Normal"
            Height          =   255
            Index           =   0
            Left            =   360
            TabIndex        =   50
            Top             =   360
            Width           =   975
         End
      End
      Begin VB.Label Label4 
         Caption         =   "Specific Currency"
         Height          =   255
         Index           =   2
         Left            =   7200
         TabIndex        =   59
         Top             =   240
         Width           =   1815
      End
      Begin VB.Label lblPCode 
         Caption         =   "Postal Code"
         Height          =   255
         Left            =   4440
         TabIndex        =   48
         Top             =   1800
         Width           =   1095
      End
      Begin VB.Label lblAgentStatus 
         Caption         =   "Agency Status"
         Height          =   255
         Left            =   4440
         TabIndex        =   47
         Top             =   240
         Width           =   1815
      End
      Begin VB.Label Label4 
         Caption         =   "Creator ID"
         Height          =   255
         Index           =   1
         Left            =   360
         TabIndex        =   46
         Top             =   2280
         Width           =   1815
      End
      Begin VB.Label Label4 
         Caption         =   "Display Currency"
         Height          =   255
         Index           =   0
         Left            =   360
         TabIndex        =   45
         Top             =   1440
         Width           =   1815
      End
   End
   Begin VB.Frame frameTabs 
      Caption         =   "1"
      Height          =   3735
      Index           =   1
      Left            =   360
      TabIndex        =   2
      Top             =   2640
      Width           =   6375
      Begin Odyssey.ctlGetCustSelections ctlGetCustSelections1 
         Height          =   2535
         Left            =   120
         TabIndex        =   33
         Top             =   240
         Width           =   5895
         _ExtentX        =   10398
         _ExtentY        =   4471
      End
   End
   Begin VB.Frame frameTabs 
      Caption         =   "9"
      Height          =   4455
      Index           =   9
      Left            =   600
      TabIndex        =   39
      Top             =   480
      Width           =   8295
      Begin Odyssey.ctlGetTerrAreaSelections ctlGetTerrAreaSelections1 
         Height          =   3975
         Left            =   120
         TabIndex        =   40
         Top             =   240
         Width           =   8055
         _ExtentX        =   14208
         _ExtentY        =   7011
      End
   End
   Begin VB.Frame frameTabs 
      Caption         =   "3"
      Height          =   3975
      Index           =   3
      Left            =   0
      TabIndex        =   4
      Top             =   840
      Width           =   7095
      Begin VB.CommandButton cmdSelDef 
         Caption         =   "Select Defaults"
         Height          =   375
         Left            =   2640
         TabIndex        =   8
         Top             =   240
         Width           =   1455
      End
      Begin VB.CommandButton cmdClearFlds 
         Caption         =   "Clear"
         Height          =   375
         Left            =   1560
         TabIndex        =   7
         Top             =   240
         Width           =   975
      End
      Begin VB.CommandButton cmdAllFlds 
         Caption         =   "Select All"
         Height          =   375
         Left            =   240
         TabIndex        =   6
         Top             =   240
         Width           =   1215
      End
      Begin VB.ListBox lstFlds 
         Columns         =   3
         Height          =   2985
         Left            =   240
         Style           =   1  'Checkbox
         TabIndex        =   5
         Top             =   720
         Width           =   3255
      End
   End
   Begin VB.Frame frameTabs 
      Caption         =   "4"
      Height          =   5055
      Index           =   4
      Left            =   840
      TabIndex        =   9
      Top             =   480
      Width           =   7215
      Begin VB.CommandButton cmdClearDisp 
         Caption         =   "Clear"
         Height          =   375
         Left            =   3600
         TabIndex        =   16
         Top             =   4200
         Width           =   975
      End
      Begin VB.CommandButton cmdAddSelAll 
         Caption         =   "Add All"
         Height          =   375
         Left            =   1320
         TabIndex        =   15
         Top             =   4200
         Width           =   975
      End
      Begin VB.CommandButton cmdResetSel 
         Caption         =   "Reset"
         Height          =   375
         Left            =   240
         TabIndex        =   14
         Top             =   4200
         Width           =   975
      End
      Begin VB.ListBox lstSelOrder 
         Height          =   3570
         Left            =   3600
         TabIndex        =   12
         Top             =   480
         Width           =   3135
      End
      Begin VB.ListBox lstSelFlds 
         Height          =   3570
         Left            =   240
         TabIndex        =   10
         Top             =   480
         Width           =   3135
      End
      Begin VB.Label Label3 
         Caption         =   "Display Order"
         Height          =   255
         Index           =   1
         Left            =   3600
         TabIndex        =   13
         Top             =   240
         Width           =   1575
      End
      Begin VB.Label Label3 
         Caption         =   "Selected Fields"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   11
         Top             =   240
         Width           =   1575
      End
   End
   Begin VB.Frame frameTabs 
      Caption         =   "5"
      Height          =   5655
      Index           =   5
      Left            =   480
      TabIndex        =   17
      Top             =   240
      Width           =   8655
      Begin Odyssey.ctlGetIndCust ctlGetIndCust1 
         Height          =   5055
         Left            =   240
         TabIndex        =   35
         Top             =   240
         Width           =   8055
         _ExtentX        =   14208
         _ExtentY        =   8916
      End
   End
   Begin VB.Frame frameTabs 
      Caption         =   "8"
      Height          =   4935
      Index           =   8
      Left            =   1800
      TabIndex        =   21
      Top             =   480
      Width           =   7215
      Begin Odyssey.ctlGetOfficeDept ctlGetOfficeDept1 
         Height          =   3975
         Left            =   480
         TabIndex        =   37
         Top             =   480
         Width           =   5535
         _ExtentX        =   9763
         _ExtentY        =   7011
      End
   End
   Begin VB.Frame frameTabs 
      Caption         =   "7"
      Height          =   4815
      Index           =   7
      Left            =   480
      TabIndex        =   20
      Top             =   720
      Width           =   8175
      Begin Odyssey.ctlGetCtrySelections ctlGetCtryStateSelections1 
         Height          =   4095
         Left            =   360
         TabIndex        =   36
         Top             =   360
         Width           =   6855
         _ExtentX        =   12091
         _ExtentY        =   7223
      End
   End
   Begin MSComctlLib.TabStrip TabStrip1 
      Height          =   1695
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   5655
      _ExtentX        =   9975
      _ExtentY        =   2990
      MultiRow        =   -1  'True
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   1
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmSQLQueryWriter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' dc-mod #0768 2013-09-05 Adhoc Query Tool hanging on certain queries
' KT APP-3510 2016-01-21 - Odyssey Adhoc Query Tool producing an Error msg 5
Option Explicit

Dim WithEvents objRepCtl As clsFieldSelect
Attribute objRepCtl.VB_VarHelpID = -1

Dim rs                  As ADODB.Recordset
Dim rsOpen              As Boolean
Dim drRS                As ADODB.Recordset
Const fMinWidth         As Long = 10320
Const fMinHeight        As Long = 6540

' dc-mod #0768
Dim bLoading            As Boolean
' end

'=================================================================

Private Sub cmbRowset_Click()
    LoadFields
    Me.lstFlds.ListIndex = 0
    cmdSelDef_Click
End Sub
Private Sub cmdCreatorClearAll_Click()
    Dim i               As Integer
    With Me.lstCreator
        For i = 0 To .ListCount - 1
            .Selected(i) = False
        Next i
    End With
End Sub
Private Sub cmdCreatorSelAll_Click()
    Dim i               As Integer
    With Me.lstCreator
        For i = 0 To .ListCount - 1
            .Selected(i) = True
        Next i
    End With
End Sub
Private Sub cmdSpecCurrClear_Click()
    Dim i               As Integer
    With Me.lstSpecCurr
        For i = 0 To .ListCount - 1
            .Selected(i) = False
        Next i
    End With
End Sub
Private Sub cmdSpecCurrSelAll_Click()
    Dim i               As Integer
    With Me.lstSpecCurr
        For i = 0 To .ListCount - 1
            .Selected(i) = True
        Next i
    End With
End Sub

' dc-mod #0768
Private Sub DataRepeater1_Click()
    DataRepeater1.Refresh
End Sub
' end

Private Sub DataRepeater1_RepeatedControlLoaded()
    Set objRepCtl = DataRepeater1.RepeatedControl.Events
End Sub
Private Sub cmdAddSelAll_Click()
    Dim i   As Integer
    With Me.lstSelFlds
        For i = 0 To .ListCount - 1
            Me.lstSelOrder.AddItem .List(i)
        Next i
        i = .ListCount - 1
        Do Until i < 0
            .RemoveItem i
            i = i - 1
        Loop
    End With
    LoadDR
End Sub
Private Sub cmdAllFlds_Click()
    Dim i   As Integer
    For i = 0 To Me.lstFlds.ListCount - 1
        Me.lstFlds.Selected(i) = True
    Next i
    LoadFieldOrder
End Sub
Private Sub cmdClearDisp_Click()
    LoadFieldOrder
End Sub
Private Sub cmdClearFlds_Click()
    Dim i   As Integer
    For i = 0 To Me.lstFlds.ListCount - 1
        Me.lstFlds.Selected(i) = False
    Next i
    LoadFieldOrder
End Sub
Private Sub clearOutputFields()
    Dim i   As Integer
    For i = 0 To Me.lstFlds.ListCount - 1
        If UCase(Me.lstFlds.List(i)) = "PAX" Or UCase(Me.lstFlds.List(i)) = "PRICE" Or UCase(Me.lstFlds.List(i)) = "COMMISSION" Then
            Me.lstFlds.Selected(i) = True
        Else
            Me.lstFlds.Selected(i) = False
        End If
    Next i
    LoadFieldOrder
End Sub
Private Sub cmdResetSel_Click()
    LoadFieldOrder
    LoadDR
End Sub
Private Sub cmdRunIt_Click(Index As Integer)

    Dim f0                  As frmSQLDisplay
    Dim f1                  As frmQryDisplay
    Dim f2                  As frmQryToText
    
    Dim clRS                As ADODB.Recordset
    Dim clRSOpen            As Boolean
    
    Dim x                   As String
    Dim w                   As String
    Dim w1                  As String
    Dim s                   As String
    Dim dsel(0 To 3)        As String
    Dim numDates            As Long
    Dim qh                  As String 'Query header
    Dim useBookingDate      As Boolean
    Dim useDepartureDate    As Boolean
    Dim wrapperRequired     As Boolean
    
    Dim i                   As Integer
    Dim fc                  As Integer
    Dim wfc                 As Integer
    Dim rc                  As Long
    Dim l                   As Long
    Dim p                   As Long
    Dim sc                  As Long
    Dim ic                  As Long
    
    Dim grpBy               As Boolean
    
    On Error Resume Next
    'reposition on last record that was modified - the data repeater
    'doesn't update until record currency is changed
    drRS.Move 0
    
    On Error GoTo RI_ERR
    
    grpBy = False
    clRSOpen = False
    rsOpen = False
    wrapperRequired = False
    
    With Me.ctlDateRanges1
        numDates = .NumberOfDates
        If Len(.BookingStartDates(",")) > 0 Then
            useBookingDate = True
        Else
            useBookingDate = False
        End If
        If Len(.DepartureStartDates(",")) > 0 Then
            useDepartureDate = True
        Else
            useDepartureDate = False
        End If
    End With

'   Write out header info
    qh = "/* Adhoc query generated " & Now() & " */" & vbCrLf & vbCrLf & _
            "set dateformat ymd" & vbCrLf & vbCrLf
    
    Set clRS = drRS.Clone
    clRSOpen = True
    
    With clRS
        .MoveFirst
        x = "select "
        If Me.optQType(1) = True And numDates = 1 Then x = x & "distinct "
        If Me.optQType(2) = True And numDates = 1 Then grpBy = True
        x = x & vbCrLf & vbTab
        fc = 0
        Do Until .EOF
            If .fields("UseField") = 1 Then
                
                If fc > 0 Then x = x & "," & vbCrLf & vbTab
                If .fields("FieldAction") > 0 And numDates = 1 Then grpBy = True
                
                Select Case .fields("FieldAction")
                    Case 0
                        If .fields("FieldName") <> .fields("FieldAs") Then
                            x = x & .fields("FieldName") & " As " & .fields("FieldAs")
                        Else
                            x = x & .fields("FieldName")
                        End If
                    Case 1
                        If numDates = 1 Then
                            x = x & "SUM(" & .fields("FieldName") & ") As " & .fields("FieldAs")
                        Else
                            wrapperRequired = True
                            For l = 0 To numDates - 1
                                x = x & "P" & Format(l + 1, "00") & _
                                    .fields("FieldName") & _
                                    " = case "
                                If useBookingDate Then
                                    x = x & vbCrLf & vbTab & vbTab & "when BookingDate < '" & Me.ctlDateRanges1.BookingStartDate(l) & "' then 0"
                                    x = x & vbCrLf & vbTab & vbTab & "when BookingDate > '" & Me.ctlDateRanges1.BookingEndDate(l) & "' then 0"
                                End If
                                If useDepartureDate Then
                                    x = x & vbCrLf & vbTab & vbTab & "when DepartureDate < '" & Me.ctlDateRanges1.DepartureStartDate(l) & "' then 0"
                                    x = x & vbCrLf & vbTab & vbTab & "when DepartureDate > '" & Me.ctlDateRanges1.DepartureEndDate(l) & "' then 0"
                                End If
                                x = x & vbCrLf & vbTab & vbTab & "else " & .fields("FieldName") & " end"
                                If l <> numDates - 1 Then x = x & "," & vbCrLf & vbTab
                            Next l
                        End If
                    Case 2
                        x = x & "COUNT(" & .fields("FieldName") & ") As " & .fields("FieldAs")
                    Case 3
                        x = x & "MIN(" & .fields("FieldName") & ") As " & .fields("FieldAs")
                    Case 4
                        x = x & "MAX(" & .fields("FieldName") & ") As " & .fields("FieldAs")
                    Case 5
                        x = x & "AVG(" & .fields("FieldName") & ") As " & .fields("FieldAs")
                    Case 6
                        x = x & "DAY(" & .fields("FieldName") & ") As " & .fields("FieldAs")
                    Case 7
                        x = x & "MONTH(" & .fields("FieldName") & ") As " & .fields("FieldAs")
                    Case 8
                        x = x & "YEAR(" & .fields("FieldName") & ") As " & .fields("FieldAs")
                End Select
                fc = fc + 1
            End If
            .MoveNext
        Loop
        rc = .RecordCount
    End With
    
    x = x & " " & vbCrLf & "from" & vbTab & GetRowsetName() & " " & vbCrLf & "where " & vbCrLf & vbTab
    w = ""
    w1 = ""
    
    With Me.ctlDateRanges1
        dsel(0) = .BookingStartDates(",")
        dsel(1) = .BookingEndDates(",")
        dsel(2) = .DepartureStartDates(",")
        dsel(3) = .DepartureEndDates(",")
    End With
    
'   Simple sql for single date range
    If numDates = 1 Then
        If Len(dsel(0)) > 0 Then
            w1 = "BookingDate between '" & _
                    dsel(0) & "' and '" & dsel(1) & "'"
        End If
        If Len(w) > 0 And Len(w1) > 0 Then w = w & " " & vbCrLf & vbTab & "and "
        If Len(w1) > 0 Then w = w & w1
        w1 = ""
        If Len(dsel(2)) > 0 Then
            w1 = "DepartureDate between '" & _
                dsel(2) & "' and '" & dsel(3) & "'"
        End If
        If Len(w) > 0 And Len(w1) > 0 Then w = w & " " & vbCrLf & vbTab & "and "
        If Len(w1) > 0 Then w = w & w1
    Else
        'Build where clause for multiple date selections
        w1 = ""
        With Me.ctlDateRanges1
            If useBookingDate Then
                w1 = vbTab & "("
                For l = 0 To numDates - 1
                    w1 = w1 & "(BookingDate between '" & _
                    .BookingStartDate(l) & _
                    "' and '" & .BookingEndDate(l) & "')"
                    If l <> numDates - 1 Then w1 = w1 & " or "
                Next l
                w1 = w1 & ")"
            End If
            If useDepartureDate Then
                If useBookingDate Then
                    w1 = w1 & vbCrLf & vbTab & " and ("
                Else
                    w1 = vbTab & "("
                End If
                For l = 0 To numDates - 1
                    w1 = w1 & "(DepartureDate between '" & _
                    .DepartureStartDate(l) & _
                    "' and '" & .DepartureEndDate(l) & "')"
                    If l <> numDates - 1 Then w1 = w1 & " or "
                Next l
                w1 = w1 & ")"
            End If
            If Len(w) > 0 And Len(w1) > 0 Then w = w & " " & vbCrLf & vbTab & "and "
            If Len(w1) > 0 Then w = w & w1
        End With
    End If
    
    w1 = Me.ctlGetCustSelections1.WhereClause
    If Len(w) > 0 And Len(w1) > 0 Then w = w & " " & vbCrLf & vbTab & "and "
    If Len(w1) > 0 Then w = w & w1
    
    w1 = Me.ctlGetProdSelections1.WhereClause
    If Len(w) > 0 And Len(w1) > 0 Then w = w & " " & vbCrLf & vbTab & "and "
    If Len(w1) > 0 Then w = w & w1

    w1 = Me.ctlGetCtryStateSelections1.WhereClause
    If Len(w) > 0 And Len(w1) > 0 Then w = w & " " & vbCrLf & vbTab & "and "
    If Len(w1) > 0 Then w = w & w1

    w1 = Me.ctlGetOfficeDept1.WhereClause
    If Len(w) > 0 And Len(w1) > 0 Then w = w & " " & vbCrLf & vbTab & "and "
    If Len(w1) > 0 Then w = w & w1
    
    w1 = Me.ctlGetIndCust1.WhereClause
    If Len(w) > 0 And Len(w1) > 0 Then w = w & " " & vbCrLf & vbTab & "and "
    If Len(w1) > 0 Then w = w & w1

    w1 = ""
    If Me.frameTS.enabled Then
        If Me.optBType(0) Then
            w1 = "trip_source = 2"
        ElseIf Me.optBType(1) Then
            w1 = "trip_source = 1"
        End If
        If Len(w) > 0 And Len(w1) > 0 Then w = w & " " & vbCrLf & vbTab & "and "
        If Len(w1) > 0 Then w = w & w1
        
        w1 = ""
        If CalcLen(Me.txtPCode) > 0 Then
            w1 = "zip like '" & FixQuote(Me.txtPCode) & "%'"
        End If
        If Len(w) > 0 And Len(w1) > 0 Then w = w & " " & vbCrLf & vbTab & "and "
        If Len(w1) > 0 Then w = w & w1
        
        w1 = ""
        With Me.lstAgentStatus
            If .ListCount <> .selCount And .selCount > 0 Then
                fc = 0
                For i = 0 To .ListCount - 1
                    If .Selected(i) Then
                        If fc > 0 Then w1 = w1 & ", "
                        w1 = w1 & .ItemData(i)
                        fc = fc + 1
                    End If
                Next i
                w1 = "agency_status_code in (" & w1 & ")"
                If Len(w) > 0 And Len(w1) > 0 Then w = w & " " & vbCrLf & vbTab & "and "
                If Len(w1) > 0 Then w = w & w1
            End If
        End With
    End If
            
    With Me.lstSpecCurr
        If .ListCount <> .selCount And .selCount > 0 Then
            w1 = ""
            fc = 0
            For i = 0 To .ListCount - 1
                If .Selected(i) Then
                    p = InStr(1, .List(i), " - ")
                    If p > 0 Then
                        If fc > 0 Then w1 = w1 & ", "
                        w1 = w1 & "'" & Trim$(Left$(.List(i), p)) & "'"
                        fc = fc + 1
                    End If
                End If
            Next i
            If fc > 0 Then w1 = "currency_code in (" & w1 & ")"
            If Len(w) > 0 And Len(w1) > 0 Then w = w & " " & vbCrLf & vbTab & "and "
            If Len(w1) > 0 Then w = w & w1
        End If
    End With
                    
    With Me.lstCreator
        If .ListCount <> .selCount And .selCount > 0 Then
            w1 = ""
            fc = 0
            For i = 0 To .ListCount - 1
                If .Selected(i) Then
                    If fc > 0 Then w1 = w1 & ", "
                    w1 = w1 & "'" & Trim$(.List(i)) & "'"
                    fc = fc + 1
                End If
            Next i
            If fc > 0 Then w1 = "creator_id in (" & w1 & ")"
            If Len(w) > 0 And Len(w1) > 0 Then w = w & " " & vbCrLf & vbTab & "and "
            If Len(w1) > 0 Then w = w & w1
        End If
    End With
                   
    x = x & w
    
    s = ""
    fc = 0
    If grpBy Then
        With clRS
            .MoveFirst
            s = " " & vbCrLf & "group by " & vbCrLf & vbTab
            fc = 0
            Do Until .EOF
                If .fields("UseField") = 1 Then
                    Select Case .fields("FieldAction")
                        Case 0
                            If fc > 0 Then s = s & "," & vbCrLf & vbTab
                            s = s & .fields("FieldName")
                            fc = fc + 1
                        Case 6, 7, 8
                            If fc > 0 Then s = s & "," & vbCrLf & vbTab
                            If .fields("FieldAction") = 6 Then s = s & "DAY("
                            If .fields("FieldAction") = 7 Then s = s & "MONTH("
                            If .fields("FieldAction") = 8 Then s = s & "YEAR("
                            s = s & .fields("FieldName") & ")"
                            fc = fc + 1
                    End Select
                End If
                .MoveNext
            Loop
        End With
    End If
    
    If fc > 0 Then x = x & s
    fc = 0
    If numDates > 1 And wrapperRequired Then
        x = x & ") as wq1 "
        With clRS
            .MoveFirst
            s = " " & vbCrLf & "group by " & vbCrLf & vbTab
            fc = 0
            Do Until .EOF
                If .fields("UseField") = 1 Then
                    Select Case .fields("FieldAction")
                        Case 0
                            If fc > 0 Then s = s & "," & vbCrLf & vbTab
                            s = s & .fields("FieldName")
                            fc = fc + 1
                        Case 6, 7, 8
                            If fc > 0 Then s = s & "," & vbCrLf & vbTab
                            If .fields("FieldAction") = 6 Then s = s & "DAY("
                            If .fields("FieldAction") = 7 Then s = s & "MONTH("
                            If .fields("FieldAction") = 8 Then s = s & "YEAR("
                            s = s & .fields("FieldName") & ")"
                            fc = fc + 1
                    End Select
                End If
                .MoveNext
            Loop
        End With
    End If
    
    If fc > 0 Then x = x & s
    
    s = ""
    fc = 0
    With clRS
        For l = 1 To rc
            .MoveFirst
            Do Until .EOF
                If .fields("UseField") = 1 And .fields("SortType") <> 0 Then
                    If .fields("SortOrder") = l Then
                        If fc > 0 Then s = s & "," & vbCrLf & vbTab
                        Select Case .fields("FieldAction")
                            Case 0
                                s = s & .fields("FieldName")
                            Case 1
                                s = s & "SUM(" & .fields("FieldName") & ")"
                            Case 2
                                s = s & "COUNT(" & .fields("FieldName") & ")"
                            Case 3
                                s = s & "MIN(" & .fields("FieldName") & ")"
                            Case 4
                                s = s & "MAX(" & .fields("FieldName") & ")"
                            Case 5
                                s = s & "AVG(" & .fields("FieldName") & ")"
                            Case 6
                                s = s & "DAY(" & .fields("FieldName") & ")"
                            Case 7
                                s = s & "MONTH(" & .fields("FieldName") & ")"
                            Case 8
                                s = s & "YEAR(" & .fields("FieldName") & ")"
                        End Select
                        If .fields("SortType") = 2 Then s = s & " desc"
                        fc = fc + 1
                    End If
                End If
                .MoveNext
            Loop
        Next l
    End With
    
    If fc > 0 Then x = x & " " & vbCrLf & "order by " & vbCrLf & vbTab & s
    
    If wrapperRequired Then
        qh = qh & vbCrLf & vbCrLf & "select" & vbCrLf & vbTab
        With clRS
            .MoveFirst
            wfc = 0
            Do Until .EOF
                If .fields("UseField") = 1 Then
                    Select Case .fields("FieldAction")
                        Case 0
                            If wfc > 0 Then qh = qh & "," & vbCrLf & vbTab
                            qh = qh & .fields("FieldName")
                            wfc = wfc + 1
                        Case 1
                            For l = 0 To numDates - 1
                                If wfc > 0 Then qh = qh & "," & vbCrLf & vbTab
                                wfc = wfc + 1
                                qh = qh & "sum(P" & Format(l + 1, "00") & .fields("FieldName") & _
                                    ") as " & .fields("FieldName") & Format(l + 1, "00")
                            Next l
                        Case 6, 7, 8
                            If wfc > 0 Then qh = qh & "," & vbCrLf & vbTab
                            If .fields("FieldAction") = 6 Then qh = qh & "DAY("
                            If .fields("FieldAction") = 7 Then qh = qh & "MONTH("
                            If .fields("FieldAction") = 8 Then qh = qh & "YEAR("
                            qh = qh & .fields("FieldName") & ")"
                            wfc = wfc + 1
                    End Select
                End If
                .MoveNext
            Loop
        End With
        qh = qh & vbCrLf & " from " & vbTab & "("
    End If
    
    x = qh & x
    Me.txtSQL = x
    
    Select Case Index
        Case 0
            Set f0 = New frmSQLDisplay
            With f0
                .txtSQL = x
                .Show vbModal, Me
                Me.Refresh
            End With
        Case 1
            Set f1 = New frmQryDisplay
            With f1
                Set rs = New ADODB.Recordset
                SetMousePointer vb6Hourglass
                rs.Open x, gDB, adOpenKeyset, adLockReadOnly
                rsOpen = True
                Set .DataGrid1.DataSource = rs
                .Caption = "Total Booking Summary Records=" & rs.RecordCount
                SetMousePointer vb6Normal
                .Show vbModal, Me
                Me.Refresh
            End With
        Case 2
            ' dc-mod #0768
            DataRepeater1.Visible = False
            Set f2 = New frmQryToText
            With f2
                .txtQTxt = Me.txtSQL
                .Show vbModal, Me
                Me.Refresh
            End With
            DataRepeater1.Visible = True
            ' end
        Case 3
            'Output results direct to Excel
            Call RunQuery
    End Select
    
RI_END:
    On Error Resume Next
    SetMousePointer vb6Normal
    If clRSOpen Then
        clRSOpen = False
        clRS.Close
    End If
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set clRS = Nothing
    Set rs = Nothing
    Exit Sub
RI_ERR:
    Ehandler Err.Number, Err.Description
    GoTo RI_END
End Sub
Private Sub RunQuery()

    Dim nRecs       As Long
    Dim osp         As VB6MousePointer
    Dim tRecs       As Long
    
    Dim qcRS                As ADODB.Recordset
    
    On Error GoTo RQT_ERR
    osp = GetMousePointer
    SetMousePointer vbHourglass
    
    rsOpen = False
    Set rs = New ADODB.Recordset
    rs.Open Me.txtSQL.Text, gDB, adOpenKeyset, adLockReadOnly
    rsOpen = True
    
    nRecs = 0
    tRecs = 0
    Set qcRS = rs.Clone
    With qcRS
        .MoveLast
        tRecs = qcRS.RecordCount
        .Close
    End With
    Set qcRS = Nothing
    
    If tRecs > 0 Then
        ' dc-mod #0768
        DataRepeater1.Visible = False
        OutputToExcel nRecs, tRecs
        DataRepeater1.Visible = True
        ' end
    Else
        MsgBox "No rows found.", vbInformation, App.title
    End If
    
    SetMousePointer osp
        
RQT_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
    
RQT_ERR:
    Ehandler Err.Number, Err.Description
    GoTo RQT_END
End Sub

Private Sub OutputToExcel(nRecs As Long, tRecs As Long)

    Dim f           As ADODB.Field
    Dim wbOpen      As Boolean
    Dim i           As Integer
    Dim x           As String
    
    Dim rw          As Long
    Dim cl          As Long
    
    Dim osp         As VB6MousePointer
    
    On Error GoTo OTE_ERR
    osp = GetMousePointer
    SetMousePointer vbHourglass
    
    nRecs = 0
    gExcelApp_Set = False
    Set gExcelApp = Nothing
    
    wbOpen = False
    Set gExcelApp = CreateObject("Excel.Application")
    gExcelApp_Set = True
    gExcelApp.Visible = True
    gExcelApp.UserControl = True
    
    gExcelApp.StatusBar = "Worksheet loading, please wait......"

    gExcelApp.Workbooks.Add
    wbOpen = True
        
    rw = 1
    With rs
        cl = 1
        If Not .EOF Then
            For Each f In .fields
                gExcelApp.Cells(rw, cl).Value = f.Name
                cl = cl + 1
            Next
            rw = rw + 1
        End If
        Do Until .EOF
            cl = 1
            For Each f In .fields
                Select Case f.Type
                    Case adDate, adDBDate, adDBTimeStamp
                        gExcelApp.Cells(rw, cl).Value = _
                               Format(NullToS(f.Value), "dd mmm yyyy")
                    Case Else
                        gExcelApp.Cells(rw, cl).Value = _
                                CStr(NullToS(f.Value))
                End Select
                cl = cl + 1
            Next
            nRecs = nRecs + 1
            .MoveNext
            rw = rw + 1
        Loop
    End With
    
    gExcelApp.StatusBar = ""
    
    ' KT APP-3510 2016-01-21 - Odyssey Adhoc Query Tool producing an Error msg 5
    ' Commented out the call below, 2013 does not need it to display the spread sheet
    'AppActivate ("Excel")
    
OTE_END:
    On Error Resume Next
    SetMousePointer osp
    If wbOpen Then
        wbOpen = False
    End If
    If gExcelApp_Set Then
        gExcelApp_Set = False
        Set gExcelApp = Nothing
    End If
    Exit Sub
OTE_ERR:
    MsgBox Err.Description, vbCritical, "Error: " & Err.Number
    GoTo OTE_END
End Sub

Private Sub cmdSelDef_Click()
    Dim i       As Integer
    Dim x       As String
    
    On Error Resume Next
    
    With Me.lstFlds
        For i = 0 To .ListCount - 1
            x = UCase$(.List(i))
            If _
                Right$(x, 3) = "_ID" Or _
                Right$(x, 5) = "_CODE" Or _
                x = "PCKG_TYPE" Or _
                x = "PRICEF" Or x = "TAXES" Or x = "SEA" Or x = "RAIL" Or _
                x = "AIR" Or x = "PROFIT" Or x = "TAX" Or x = "COST" Then
                If x <> "CREATOR_ID" Then
                    .Selected(i) = False
                Else
                    .Selected(i) = True
                End If
            Else
                .Selected(i) = True
            End If
        Next i
    End With
    LoadFieldOrder
End Sub
Private Sub LoadFieldOrder()

    Dim i       As Integer
    Dim j       As Long
    
    On Error GoTo LFO_ERR
    
    Me.lstSelFlds.clear
    Me.lstSelOrder.clear
    
    Set drRS = New ADODB.Recordset
    With drRS
        .fields.Append "FieldName", adVarChar, 255, adFldMayBeNull
        .fields.Append "UseField", adInteger, 4, adFldMayBeNull
        .fields.Append "FieldAs", adVarChar, 255, adFldMayBeNull
        .fields.Append "SortType", adInteger, 4, adFldMayBeNull
        .fields.Append "SortOrder", adInteger, 4, adFldMayBeNull
        .fields.Append "FieldAction", adInteger, 4, adFldMayBeNull
        .fields.Append "RowCounter", adInteger, 4, adFldMayBeNull
        .Open
    End With
    
    With Me.lstFlds
        For i = 0 To .ListCount - 1
            If .Selected(i) Then
                Me.lstSelFlds.AddItem .List(i)

                drRS.AddNew
                drRS.fields("FieldName") = .List(i)
                drRS.fields("UseField") = 1
                ' dc-mod #0768
                drRS.fields("FieldAs") = .List(i) 'normal
                'drRS.fields("FieldAs") = "SumOf" + .List(i) 'sum
                drRS.fields("SortType") = 0
                drRS.fields("SortOrder") = 0
                drRS.fields("FieldAction") = 0  'Normal
                ''drRS.fields("FieldAction") = 1  'Sum
                ' end
                drRS.fields("RowCounter") = 0
                drRS.Update

            End If
        Next i
        j = drRS.RecordCount
    End With
    
    With drRS
        If Not .EOF Then
            .MoveFirst
            Do Until .EOF
                .fields("RowCounter") = j
                .Update
                .MoveNext
            Loop
            .MoveFirst
        End If
    End With

    Set Me.DataRepeater1.DataSource = drRS
    
LFO_END:
    Exit Sub
LFO_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LFO_END
End Sub
Private Sub LoadDR()

    Dim i       As Integer
    Dim j       As Long
    
    On Error GoTo LDR_ERR
    
    Set drRS = Nothing
    If Me.lstSelOrder.ListCount < 1 Then GoTo LDR_END
    
    Set drRS = New ADODB.Recordset
    With drRS
        .fields.Append "FieldName", adVarChar, 255, adFldMayBeNull
        .fields.Append "UseField", adInteger, 4, adFldMayBeNull
        .fields.Append "FieldAs", adVarChar, 255, adFldMayBeNull
        .fields.Append "SortType", adInteger, 4, adFldMayBeNull
        .fields.Append "SortOrder", adInteger, 4, adFldMayBeNull
        .fields.Append "FieldAction", adInteger, 4, adFldMayBeNull
        .fields.Append "RowCounter", adInteger, 4, adFldMayBeNull
        .Open
    End With
    
    With Me.lstSelOrder
        For i = 0 To .ListCount - 1
            drRS.AddNew
            drRS.fields("FieldName") = .List(i)
            drRS.fields("UseField") = 1
            ' dc-mod #0768
            drRS.fields("FieldAs") = .List(i) 'normal
            'drRS.fields("FieldAs") = "SumOf" + .List(i) 'sum
            drRS.fields("SortType") = 0
            drRS.fields("SortOrder") = 0
            drRS.fields("FieldAction") = 0  'Normal
            '''drRS.fields("FieldAction") = 1  'Sum
            ' end
            drRS.fields("RowCounter") = 0
            drRS.Update
        Next i
        j = drRS.RecordCount
    End With
    
    With drRS
        .MoveFirst
        Do Until .EOF
            .fields("RowCounter") = j
            .Update
            .MoveNext
        Loop
        .MoveFirst
    End With

    Set Me.DataRepeater1.DataSource = drRS

LDR_END:
    Exit Sub
LDR_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LDR_END
End Sub
Private Sub Form_Load()
    Dim x   As String
    Dim i   As Integer
    
    On Error GoTo FL_ERR
    
    bLoading = True     ' dc-mod #0768
    
    Me.width = fMinWidth
    Me.height = fMinHeight
    
    With Me.TabStrip1
        .tabs.clear
        .tabs.Add 1, "DATES", "Date Ranges"
        .tabs.Add 2, "CUST", "Customer"
        .tabs.Add 3, "PROD", "Product"
        .tabs.Add 4, "STATE", "Country/State"
        .tabs.Add 5, "OFFICE", "Office/Department"
        .tabs.Add 6, "IND", "Individual Customers"
        '.tabs.Add 7, "AREA", "Territory/Area"
        .tabs.Add 7, "ADDTL", "Additional Selections"
        .tabs.Add 8, "OUT", "Output Fields"
        .tabs.Add 9, "DISP", "Field Order"
        .tabs.Add 10, "RUN", "SQL"
        For i = Me.frameTabs.LBound To Me.frameTabs.UBound
            Me.frameTabs(i).Caption = ""
            Me.frameTabs(i).BorderStyle = vb6BorderStyleNone
            Me.frameTabs(i).Left = .ClientLeft
            Me.frameTabs(i).width = .ClientWidth
            Me.frameTabs(i).height = .ClientHeight
            Me.frameTabs(i).Top = .ClientTop
        Next i
    End With

    x = gDBConnString(3)
    Me.ctlGetCustSelections1.ConnectionString = x
    Me.ctlGetProdSelections1.ConnectionString = x
    
    'Clear all product selections
    'Me.ctlGetProdSelections1.cmdClearAll_Click (0)
    'Me.ctlGetProdSelections1.cmdClearAll_Click (1)
    'Me.ctlGetProdSelections1.cmdClearAll_Click (2)
    'Me.ctlGetProdSelections1
    'Me.ctlGetProdSelections1.cmdClearAll_Click (3)
    
    Me.ctlGetCtryStateSelections1.ConnectionString = x
    Me.ctlGetOfficeDept1.ConnectionString = x
    Me.ctlGetIndCust1.ConnectionString = x
    Me.ctlGetTerrAreaSelections1.ConnectionString = x

    Me.txtODBCTimeout = 300
    Me.spinODBC.Value = 300

    LoadRowsetCombo
    LoadDisplayCurrency
    LoadAgencyStatus
    LoadCreators
    LoadFields
    
    Me.lstFlds.ListIndex = 0
    
    'Unselect All Output fields (except Pax, Price, Commission fields)
    'cmdSelDef_Click
    clearOutputFields
    
    With Me.ctlDateRanges1
        .MaximumDates = 24
        .MinimumDates = 1
        .NumberOfDates = 1
        .UseBookingDates = True
        .UseDepartureDates = False
    End With
    
    Me.optQType(0) = True
    Me.optQType(1) = False
    Me.optQType(2) = False
    Me.optBType(2) = True
    
    SetVisFrame "DATES"
    
    bLoading = False    ' dc-mod #0768

FL_END:
    Exit Sub
FL_ERR:
    Ehandler Err.Number, Err.Description, "Error during initialisation."
    GoTo FL_END
End Sub
Private Sub LoadFields()

    Dim tRS             As ADODB.Recordset
    Dim tRSOpen         As Boolean
    Dim f               As ADODB.Field
    Dim ts              As Boolean
    Dim osp             As VB6MousePointer
    
    On Error Resume Next
    
    osp = GetMousePointer
    Set tRS = New ADODB.Recordset
    SetMousePointer vb6Hourglass
    tRS.Open "select * from " & GetRowsetName() & " where trip_id < 0", gDB, adOpenForwardOnly, adLockReadOnly
    Me.lstFlds.clear
    With tRS
        For Each f In .fields
            Me.lstFlds.AddItem f.Name
            If UCase$(f.Name) = "TRIP_SOURCE" Then ts = True
        Next
        tRS.Close
    End With
    
    Set tRS = Nothing
    SetMousePointer osp
    
    Me.frameTS.enabled = ts
    Me.lstAgentStatus.enabled = ts
    Me.lblAgentStatus.enabled = ts
    Me.lblPCode.enabled = ts
    Me.txtPCode.enabled = ts
    Me.lstAgentStatus.enabled = ts
    Me.optBType(0).enabled = ts
    Me.optBType(1).enabled = ts
    Me.optBType(2).enabled = ts
    
End Sub
Private Sub LoadDisplayCurrency()
    
    Dim txtSQL          As String
    
    txtSQL = "SELECT DISTINCT 0, " & _
        "currency_code + ' - ' + description " & _
        "FROM curr WHERE currency_type = 2 " & _
        "AND base_currency = '" & gCurr & _
        "' ORDER by currency_code + ' - ' + description"
    Call LoadBox(cmbCurr, txtSQL, 0)
    Call LoadBox(lstSpecCurr, txtSQL, 0)
    cmdSpecCurrSelAll_Click
    
End Sub
Private Sub LoadAgencyStatus()

    Dim txtSQL          As String
    Dim i               As Integer
    
    txtSQL = "select id, description from " & _
            "vwLK_AGENT_STATUS order by description"
    Call LoadBox(lstAgentStatus, txtSQL, 0)
    
    With Me.lstAgentStatus
        For i = 0 To .ListCount - 1
            .Selected(i) = True
        Next i
    End With
    
End Sub
Private Sub LoadCreators()

    Dim tRS             As ADODB.Recordset
    Dim tRSOpen         As Boolean
    Dim f               As ADODB.Field
    Dim txtSQL          As String
    Dim i               As Integer
    Dim osp             As VB6MousePointer
    
    On Error GoTo LC_ERR
    
    tRSOpen = False
    osp = GetMousePointer
    Set tRS = New ADODB.Recordset
    SetMousePointer vb6Hourglass
    txtSQL = "select usr_id from users order by usr_id"
    tRS.Open txtSQL, gDB, adOpenForwardOnly, adLockReadOnly
    tRSOpen = True
    
    Me.lstCreator.clear
    With tRS
        Do Until .EOF
            Me.lstCreator.AddItem ![usr_id]
            .MoveNext
        Loop
    End With
    With Me.lstCreator
        For i = 0 To .ListCount - 1
            .Selected(i) = True
        Next i
        .ListIndex = 0
    End With

LC_END:
    On Error Resume Next
    SetMousePointer osp
    If tRSOpen Then
        tRSOpen = False
        tRS.Close
    End If
    Set tRS = Nothing
    Exit Sub
LC_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LC_END
End Sub
Private Sub Form_Resize()
    Dim i       As Integer
    
    On Error Resume Next
    
    If Me.height < fMinHeight Then Me.height = fMinHeight
    If Me.width < fMinWidth Then Me.width = fMinWidth
    
    With Me.TabStrip1
        .Top = Me.ScaleTop
        .height = Me.ScaleHeight
        .width = Me.ScaleWidth
        .Left = Me.ScaleLeft
        For i = Me.frameTabs.LBound To Me.frameTabs.UBound
            Me.frameTabs(i).Caption = ""
            Me.frameTabs(i).BorderStyle = vb6BorderStyleNone
            Me.frameTabs(i).Left = .ClientLeft
            Me.frameTabs(i).width = .ClientWidth
            Me.frameTabs(i).height = .ClientHeight
            Me.frameTabs(i).Top = .ClientTop
        Next i
    End With
    With Me.ctlGetCustSelections1
        .Top = 0
        .height = Me.frameTabs(1).height - 50
        .width = Me.frameTabs(1).width - 50
        .Left = 0
    End With
    With Me.ctlGetProdSelections1
        .Top = 0
        .height = Me.frameTabs(1).height - 50
        .width = Me.frameTabs(1).width - 50
        .Left = 0
    End With
    With Me.ctlGetCtryStateSelections1
        .Top = 0
        .height = Me.frameTabs(1).height - 50
        .width = Me.frameTabs(1).width - 50
        .Left = 0
    End With
    With Me.ctlGetOfficeDept1
        .Top = 0
        .height = Me.frameTabs(1).height - 50
        .width = Me.frameTabs(1).width - 50
        .Left = 0
    End With
    With Me.ctlDateRanges1
        .height = Me.frameTabs(1).height - (.Top + 50)
        .width = Me.frameTabs(1).width - 50
        .Left = 0
    End With
    With Me.ctlGetTerrAreaSelections1
        .Top = 0
        .height = Me.frameTabs(1).height - 50
        .width = Me.frameTabs(1).width - 50
        .Left = 0
    End With
    With Me.ctlGetIndCust1
        .Top = 0
        .height = Me.frameTabs(1).height - 50
        .width = Me.frameTabs(1).width - 50
        .Left = 0
    End With
    With Me.DataRepeater1
        .height = Me.frameTabs(1).height - (.Top + 200)
        .width = Me.frameTabs(1).width - 50
        .Left = 0
    End With
    With Me.lstFlds
        .height = Me.frameTabs(1).height - (Me.cmdAllFlds.Top + Me.cmdAllFlds.height + 50)
        .width = Me.frameTabs(1).width - 50
        .Left = 0
    End With
End Sub

Private Sub lstFlds_Click()
    LoadFieldOrder
End Sub
Private Sub lstSelFlds_DblClick()
    With Me.lstSelFlds
        Me.lstSelOrder.AddItem .List(.ListIndex)
        .RemoveItem .ListIndex
    End With
    LoadDR
End Sub
Private Sub lstSelOrder_DblClick()
    With Me.lstSelOrder
        Me.lstSelFlds.AddItem .List(.ListIndex)
        .RemoveItem .ListIndex
    End With
    LoadDR
End Sub
Private Sub objRepCtl_FieldActionChange()
    Dim i   As Integer
    On Error Resume Next
    i = 1
End Sub
Private Sub objRepCtl_FieldAsChange()
    Dim i   As Integer
    On Error Resume Next
    i = 1
End Sub
Private Sub objRepCtl_FieldNameChange()
    Dim i   As Integer
    On Error Resume Next
    i = 1
End Sub
Private Sub objRepCtl_RowCounterChange()
    Dim i   As Integer
    On Error Resume Next
    i = 1
End Sub
Private Sub objRepCtl_SortOrderChange()
    Dim i   As Integer
    On Error Resume Next
    i = 1
End Sub
Private Sub objRepCtl_SortTypeChange()
    Dim i   As Integer
    On Error Resume Next
    i = 1
End Sub
Private Sub objRepCtl_UseFieldChange()
    Dim i   As Integer
    On Error Resume Next
    i = 1
End Sub
Private Sub spinODBC_Change()
    Me.txtODBCTimeout = Me.spinODBC.Value
    gDB.CommandTimeout = CLng(Me.txtODBCTimeout)
End Sub
Private Sub TabStrip1_Click()
    SetVisFrame Me.TabStrip1.SelectedItem.Key
End Sub
Private Sub SetVisFrame(sKey As String)
    
    Dim i       As Integer
    
    On Error Resume Next
    
    For i = Me.frameTabs.LBound To Me.frameTabs.UBound
        Me.frameTabs(i).Visible = False
    Next i

    Select Case sKey
        Case "DATES"
            Me.frameTabs(0).Visible = True
        Case "CUST"
            Me.frameTabs(1).Visible = True
        Case "PROD"
            Me.frameTabs(2).Visible = True
        Case "STATE"
            Me.frameTabs(7).Visible = True
        Case "OFFICE"
            Me.frameTabs(8).Visible = True
        Case "OUT"
            Me.frameTabs(3).Visible = True
        Case "DISP"
            Me.frameTabs(4).Visible = True
        Case "IND"
            Me.frameTabs(5).Visible = True
        Case "RUN"
            Me.frameTabs(6).Visible = True
        'Case "AREA"
        '    Me.frameTabs(9).Visible = True
        Case "ADDTL"
            Me.frameTabs(10).Visible = True
    End Select
End Sub
Private Sub LoadRowsetCombo()

    Dim rsOpen      As Boolean
    Dim rs          As ADODB.Recordset
    Dim x           As String
    Dim f           As ADODB.Field
    Dim osp         As VB6MousePointer
    
    On Error GoTo LRC_ERR
    
    rsOpen = False
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    Me.cmbRowset.clear
    
    Set rs = New ADODB.Recordset
    Set whQRS = New ADODB.Recordset
    x = "select * from vw_WarehouseQueries order by whQ_DisplayName"
    rs.Open x, gDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs
        For Each f In .fields
            whQRS.fields.Append f.Name, f.Type, f.DefinedSize, adFldMayBeNull
        Next
        whQRS.Open
        Do Until .EOF
            whQRS.AddNew
            For Each f In .fields
                whQRS.fields(f.Name).Value = f.Value
            Next
            whQRS.Update
            .MoveNext
        Loop
    End With
    With whQRS
        .MoveFirst
        Do Until .EOF
            Me.cmbRowset.AddItem ![whQ_DisplayName]
            .MoveNext
        Loop
        Me.cmbRowset.ListIndex = 0
    End With

LRC_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LRC_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LRC_END
End Sub
Private Function GetRowsetName() As String
    Dim f       As Boolean
    Dim x       As String
    
    f = False
    x = ""
    On Error GoTo GRN_ERR
    
    With whQRS
        .MoveFirst
        Do Until .EOF Or f
            If ![whQ_DisplayName] = Me.cmbRowset Then
                f = True
                x = ![whQ_InternalName]
            Else
                .MoveNext
            End If
        Loop
    End With
GRN_END:
    GetRowsetName = x
    Exit Function
GRN_ERR:
    Ehandler Err.Number, Err.Description
    GoTo GRN_END
End Function

