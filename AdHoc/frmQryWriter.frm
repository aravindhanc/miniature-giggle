VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{5C8CED40-8909-11D0-9483-00A0C91110ED}#1.0#0"; "MSDATREP.OCX"
Begin VB.Form frmQryWriter 
   Caption         =   "Odyssey Query Writer"
   ClientHeight    =   6660
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9330
   LinkTopic       =   "Form1"
   ScaleHeight     =   6660
   ScaleWidth      =   9330
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame frameTabs 
      Caption         =   "5"
      Height          =   5655
      Index           =   5
      Left            =   480
      TabIndex        =   10
      Top             =   120
      Width           =   8655
      Begin Odyssey.ctlGetIndCust ctlGetIndCust1 
         Height          =   5535
         Left            =   120
         TabIndex        =   53
         Top             =   0
         Width           =   8295
         _ExtentX        =   14631
         _ExtentY        =   9763
      End
   End
   Begin VB.Frame frameTabs 
      Caption         =   "1"
      Height          =   3735
      Index           =   1
      Left            =   360
      TabIndex        =   49
      Top             =   2520
      Width           =   6375
      Begin Odyssey.ctlGetCustSelections ctlGetCustSelections1 
         Height          =   2295
         Left            =   480
         TabIndex        =   51
         Top             =   600
         Width           =   4215
         _ExtentX        =   7435
         _ExtentY        =   4048
      End
   End
   Begin VB.Frame frameTabs 
      Caption         =   "6"
      Height          =   5775
      Index           =   6
      Left            =   600
      TabIndex        =   0
      Top             =   0
      Width           =   8415
      Begin MSDataRepeaterLib.DataRepeater DataRepeater1 
         Height          =   4755
         Left            =   360
         TabIndex        =   1
         Top             =   840
         Width           =   7815
         _ExtentX        =   13785
         _ExtentY        =   8387
         _StreamID       =   -1412567295
         _Version        =   393216
         RowIndicator    =   0   'False
         BackColor       =   16777215
         BorderStyle     =   0
         Appearance      =   0
         RowDividerStyle =   0
         Caption         =   "Use   FieldName                               Sort                     Order     Action             DisplayName"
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
         EndProperty
         BeginProperty RepeaterBinding(6) {7D21A594-FC9B-11D0-A320-00AA00688B10} 
            _StreamID       =   -1412567295
            _Version        =   65536
            PropertyName    =   "SortOrder"
            DataField       =   "SortOrder"
         EndProperty
      End
      Begin VB.CommandButton cmdRunIt 
         Caption         =   "Show Grid"
         Height          =   375
         Index           =   1
         Left            =   5400
         TabIndex        =   9
         Top             =   240
         Width           =   1215
      End
      Begin VB.CommandButton cmdRunIt 
         Caption         =   "Create Output"
         Height          =   375
         Index           =   2
         Left            =   6840
         TabIndex        =   8
         Top             =   240
         Width           =   1455
      End
      Begin VB.CommandButton cmdRunIt 
         Caption         =   "Show SQL"
         Height          =   375
         Index           =   0
         Left            =   3960
         TabIndex        =   7
         Top             =   240
         Width           =   1215
      End
      Begin VB.Frame Frame1 
         Caption         =   "Query Type"
         Height          =   615
         Left            =   360
         TabIndex        =   3
         Top             =   120
         Width           =   3495
         Begin VB.OptionButton optQType 
            Caption         =   "Normal"
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   6
            Top             =   240
            Width           =   975
         End
         Begin VB.OptionButton optQType 
            Caption         =   "Distinct"
            Height          =   255
            Index           =   1
            Left            =   1200
            TabIndex        =   5
            Top             =   240
            Width           =   975
         End
         Begin VB.OptionButton optQType 
            Caption         =   "Group By"
            Height          =   255
            Index           =   2
            Left            =   2280
            TabIndex        =   4
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.TextBox txtSQL 
         BackColor       =   &H0000FFFF&
         Height          =   285
         Left            =   3720
         TabIndex        =   2
         Top             =   480
         Visible         =   0   'False
         Width           =   150
      End
   End
   Begin VB.Frame frameTabs 
      Caption         =   "8"
      Height          =   4935
      Index           =   8
      Left            =   1800
      TabIndex        =   34
      Top             =   360
      Width           =   7215
      Begin Odyssey.ctlGetOfficeDept ctlGetOfficeDept1 
         Height          =   3615
         Left            =   480
         TabIndex        =   55
         Top             =   480
         Width           =   6255
         _ExtentX        =   11033
         _ExtentY        =   6376
      End
   End
   Begin VB.Frame frameTabs 
      Caption         =   "7"
      Height          =   4815
      Index           =   7
      Left            =   480
      TabIndex        =   33
      Top             =   600
      Width           =   8175
      Begin Odyssey.ctlGetCtrySelections ctlGetCtryStateSelections1 
         Height          =   3135
         Left            =   480
         TabIndex        =   54
         Top             =   840
         Width           =   6375
         _ExtentX        =   11245
         _ExtentY        =   5530
      End
   End
   Begin VB.Frame frameTabs 
      Caption         =   "4"
      Height          =   5055
      Index           =   4
      Left            =   840
      TabIndex        =   36
      Top             =   360
      Width           =   7215
      Begin VB.ListBox lstSelFlds 
         Height          =   3570
         Left            =   240
         TabIndex        =   41
         Top             =   480
         Width           =   3135
      End
      Begin VB.ListBox lstSelOrder 
         Height          =   3570
         Left            =   3600
         TabIndex        =   40
         Top             =   480
         Width           =   3135
      End
      Begin VB.CommandButton cmdResetSel 
         Caption         =   "Reset"
         Height          =   375
         Left            =   240
         TabIndex        =   39
         Top             =   4200
         Width           =   975
      End
      Begin VB.CommandButton cmdAddSelAll 
         Caption         =   "Add All"
         Height          =   375
         Left            =   1320
         TabIndex        =   38
         Top             =   4200
         Width           =   975
      End
      Begin VB.CommandButton cmdClearDisp 
         Caption         =   "Clear"
         Height          =   375
         Left            =   3600
         TabIndex        =   37
         Top             =   4200
         Width           =   975
      End
      Begin VB.Label Label3 
         Caption         =   "Selected Fields"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   43
         Top             =   240
         Width           =   1575
      End
      Begin VB.Label Label3 
         Caption         =   "Display Order"
         Height          =   255
         Index           =   1
         Left            =   3600
         TabIndex        =   42
         Top             =   240
         Width           =   1575
      End
   End
   Begin VB.Frame frameTabs 
      Caption         =   "3"
      Height          =   3975
      Index           =   3
      Left            =   0
      TabIndex        =   44
      Top             =   720
      Width           =   7095
      Begin VB.ListBox lstFlds 
         Columns         =   3
         Height          =   2985
         Left            =   240
         Style           =   1  'Checkbox
         TabIndex        =   48
         Top             =   720
         Width           =   3255
      End
      Begin VB.CommandButton cmdAllFlds 
         Caption         =   "Select All"
         Height          =   375
         Left            =   240
         TabIndex        =   47
         Top             =   240
         Width           =   1215
      End
      Begin VB.CommandButton cmdClearFlds 
         Caption         =   "Clear"
         Height          =   375
         Left            =   1560
         TabIndex        =   46
         Top             =   240
         Width           =   975
      End
      Begin VB.CommandButton cmdSelDef 
         Caption         =   "Select Defaults"
         Height          =   375
         Left            =   2640
         TabIndex        =   45
         Top             =   240
         Width           =   1455
      End
   End
   Begin VB.Frame frameTabs 
      Caption         =   "2"
      Height          =   3735
      Index           =   2
      Left            =   360
      TabIndex        =   35
      Top             =   1920
      Width           =   6255
      Begin Odyssey.ctlGetProdSelections ctlGetProdSelections1 
         Height          =   2175
         Left            =   600
         TabIndex        =   52
         Top             =   720
         Width           =   4215
         _ExtentX        =   7435
         _ExtentY        =   3836
      End
   End
   Begin VB.Frame frameTabs 
      Caption         =   "0"
      Height          =   4215
      Index           =   0
      Left            =   240
      TabIndex        =   11
      Top             =   720
      Width           =   8295
      Begin VB.CheckBox chkUse 
         Caption         =   "Check1"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   20
         Top             =   1080
         Width           =   255
      End
      Begin VB.CheckBox chkUse 
         Caption         =   "Check1"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   19
         Top             =   1440
         Width           =   255
      End
      Begin VB.CheckBox chkUse 
         Caption         =   "Check1"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   18
         Top             =   1800
         Width           =   255
      End
      Begin VB.TextBox txtAgencyNameLike 
         Height          =   285
         Left            =   2760
         TabIndex        =   17
         Top             =   1800
         Width           =   3855
      End
      Begin VB.CheckBox chkUse 
         Caption         =   "Check1"
         Height          =   255
         Index           =   3
         Left            =   240
         TabIndex        =   16
         Top             =   2160
         Width           =   255
      End
      Begin VB.TextBox txtTourLike 
         Height          =   285
         Left            =   2760
         TabIndex        =   15
         Top             =   2160
         Width           =   1575
      End
      Begin VB.TextBox txtResAgent 
         Height          =   285
         Left            =   2760
         TabIndex        =   14
         Top             =   2520
         Width           =   2415
      End
      Begin VB.CheckBox chkUse 
         Caption         =   "Check1"
         Height          =   255
         Index           =   4
         Left            =   240
         TabIndex        =   13
         Top             =   2520
         Width           =   255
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
         TabIndex        =   12
         Top             =   240
         Width           =   6735
      End
      Begin MSComCtl2.DTPicker SBDate 
         Height          =   315
         Left            =   2760
         TabIndex        =   21
         Top             =   1080
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   556
         _Version        =   393216
         Format          =   52756481
         CurrentDate     =   37803
      End
      Begin MSComCtl2.DTPicker EBDate 
         Height          =   315
         Left            =   5040
         TabIndex        =   22
         Top             =   1080
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   556
         _Version        =   393216
         Format          =   52756481
         CurrentDate     =   37833
      End
      Begin MSComCtl2.DTPicker SDDate 
         Height          =   315
         Left            =   2760
         TabIndex        =   23
         Top             =   1440
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   556
         _Version        =   393216
         Format          =   52756481
         CurrentDate     =   37803
      End
      Begin MSComCtl2.DTPicker EDDate 
         Height          =   315
         Left            =   5040
         TabIndex        =   24
         Top             =   1440
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   556
         _Version        =   393216
         Format          =   52756481
         CurrentDate     =   37833
      End
      Begin VB.Label Label2 
         Caption         =   "Departures from"
         Height          =   255
         Index           =   1
         Left            =   720
         TabIndex        =   32
         Top             =   1440
         Width           =   1215
      End
      Begin VB.Label Label2 
         Caption         =   "Bookings from"
         Height          =   255
         Index           =   0
         Left            =   720
         TabIndex        =   31
         Top             =   1080
         Width           =   1335
      End
      Begin VB.Label Label1 
         Caption         =   "to"
         Height          =   255
         Index           =   0
         Left            =   4560
         TabIndex        =   30
         Top             =   1080
         Width           =   375
      End
      Begin VB.Label Label1 
         Caption         =   "to"
         Height          =   255
         Index           =   1
         Left            =   4560
         TabIndex        =   29
         Top             =   1440
         Width           =   375
      End
      Begin VB.Label Label2 
         Caption         =   "Agency Name Like"
         Height          =   255
         Index           =   2
         Left            =   720
         TabIndex        =   28
         Top             =   1800
         Width           =   1575
      End
      Begin VB.Label Label2 
         Caption         =   "Tour Code Like"
         Height          =   255
         Index           =   3
         Left            =   720
         TabIndex        =   27
         Top             =   2160
         Width           =   1575
      End
      Begin VB.Label Label2 
         Caption         =   "Res Agent like"
         Height          =   255
         Index           =   4
         Left            =   720
         TabIndex        =   26
         Top             =   2520
         Width           =   1575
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
         TabIndex        =   25
         Top             =   240
         Width           =   855
      End
      Begin VB.Line Line1 
         X1              =   240
         X2              =   8040
         Y1              =   720
         Y2              =   720
      End
   End
   Begin MSComctlLib.TabStrip TabStrip1 
      Height          =   1695
      Left            =   120
      TabIndex        =   50
      Top             =   0
      Width           =   5655
      _ExtentX        =   9975
      _ExtentY        =   2990
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   1
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmQryWriter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Dim WithEvents objRepCtl As clsFieldSelect
Attribute objRepCtl.VB_VarHelpID = -1

Dim rs                  As ADODB.Recordset
Dim rsOpen              As Boolean
Dim drRS                As ADODB.Recordset
Const fMinWidth         As Long = 10320
Const fMinHeight        As Long = 6540

'=================================================================
Private Sub cmbRowset_Click()
    LoadFields
    Me.lstFlds.ListIndex = 0
    cmdSelDef_Click
End Sub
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
        Me.lstFlds.selected(i) = True
    Next i
    LoadFieldOrder
End Sub
Private Sub cmdClearDisp_Click()
    LoadFieldOrder
End Sub
Private Sub cmdClearFlds_Click()
    Dim i   As Integer
    For i = 0 To Me.lstFlds.ListCount - 1
        Me.lstFlds.selected(i) = False
    Next i
    LoadFieldOrder
End Sub
Private Sub cmdResetSel_Click()
    LoadFieldOrder
    LoadDR
End Sub
Private Sub cmdRunIt_Click(Index As Integer)

    Dim f0          As frmSQLDisplay
    Dim f1          As frmQryDisplay
    Dim f2          As frmQryToText
    
    Dim clRS        As ADODB.Recordset
    Dim clRSOpen    As Boolean
    
    Dim x           As String
    Dim w           As String
    Dim w1          As String
    Dim s           As String
    Dim i           As Integer
    Dim fc          As Integer
    Dim rc          As Long
    Dim l           As Long
    Dim grpBy       As Boolean
    
    On Error GoTo RI_ERR
    grpBy = False
    clRSOpen = False
    rsOpen = False
    
    Set clRS = drRS.Clone
    clRSOpen = True
    With clRS
        .MoveFirst
        x = "select "
        If Me.optQType(1) = True Then x = x & "distinct "
        If Me.optQType(2) = True Then grpBy = True
        x = x & vbCrLf & vbTab
        fc = 0
        Do Until .EOF
            If .Fields("UseField") = 1 Then
                
                If fc > 0 Then x = x & "," & vbCrLf & vbTab
                If .Fields("FieldAction") > 0 Then grpBy = True
                
                Select Case .Fields("FieldAction")
                    Case 0
                        If .Fields("FieldName") <> .Fields("FieldAs") Then
                            x = x & .Fields("FieldName") & " As " & .Fields("FieldAs")
                        Else
                            x = x & .Fields("FieldName")
                        End If
                    Case 1
                        x = x & "SUM(" & .Fields("FieldName") & ") As " & .Fields("FieldAs")
                    Case 2
                        x = x & "COUNT(" & .Fields("FieldName") & ") As " & .Fields("FieldAs")
                    Case 3
                        x = x & "MIN(" & .Fields("FieldName") & ") As " & .Fields("FieldAs")
                    Case 4
                        x = x & "MAX(" & .Fields("FieldName") & ") As " & .Fields("FieldAs")
                    Case 5
                        x = x & "AVG(" & .Fields("FieldName") & ") As " & .Fields("FieldAs")
                    Case 6
                        x = x & "DAY(" & .Fields("FieldName") & ") As " & .Fields("FieldAs")
                    Case 7
                        x = x & "MONTH(" & .Fields("FieldName") & ") As " & .Fields("FieldAs")
                    Case 8
                        x = x & "YEAR(" & .Fields("FieldName") & ") As " & .Fields("FieldAs")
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
    If Me.chkUse(0) = 1 Then
        w1 = "BookingDate between '" & _
            Format(Me.SBDate, "yyyy-mm-dd") & "' and '" & _
            Format(Me.EBDate, "yyyy-mm-dd") & "'"
    End If
    If Len(w) > 0 And Len(w1) > 0 Then w = w & " " & vbCrLf & vbTab & "and "
    If Len(w1) > 0 Then w = w & w1
    
    w1 = ""
    If Me.chkUse(1) = 1 Then
        w1 = "DepartureDate between '" & _
            Format(Me.SDDate, "yyyy-mm-dd") & "' and '" & _
            Format(Me.EDDate, "yyyy-mm-dd") & "'"
    End If
    If Len(w) > 0 And Len(w1) > 0 Then w = w & " " & vbCrLf & vbTab & "and "
    If Len(w1) > 0 Then w = w & w1
    
    w1 = ""
    If Me.chkUse(2) = 1 Then
        w1 = "AgencyName Like '" & Me.txtAgencyNameLike & "%'"
    End If
    If Len(w) > 0 And Len(w1) > 0 Then w = w & " " & vbCrLf & vbTab & "and "
    If Len(w1) > 0 Then w = w & w1
        
    w1 = ""
    If Me.chkUse(3) = 1 Then
        w1 = "TourCode Like '" & Me.txtTourLike & "%'"
    End If
    If Len(w) > 0 And Len(w1) > 0 Then w = w & " " & vbCrLf & vbTab & "and "
    If Len(w1) > 0 Then w = w & w1
        
    w1 = ""
    If Me.chkUse(4) = 1 Then
        w1 = "creator_id Like '" & Me.txtResAgent & "%'"
    End If
    If Len(w) > 0 And Len(w1) > 0 Then w = w = w & " " & vbCrLf & vbTab & "and "
    If Len(w1) > 0 Then w = w & w1
        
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

    x = x & w
    
    s = ""
    fc = 0
    If grpBy Then
        With clRS
            .MoveFirst
            s = " " & vbCrLf & "group by " & vbCrLf & vbTab
            fc = 0
            Do Until .EOF
                If .Fields("UseField") = 1 Then
                    Select Case .Fields("FieldAction")
                        Case 0
                            If fc > 0 Then s = s & "," & vbCrLf & vbTab
                            s = s & .Fields("FieldName")
                            fc = fc + 1
                        Case 6, 7, 8
                            If fc > 0 Then s = s & "," & vbCrLf & vbTab
                            If .Fields("FieldAction") = 6 Then s = s & "DAY("
                            If .Fields("FieldAction") = 7 Then s = s & "MONTH("
                            If .Fields("FieldAction") = 8 Then s = s & "YEAR("
                            s = s & .Fields("FieldName") & ")"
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
                If .Fields("UseField") = 1 And .Fields("SortType") <> 0 Then
                    If .Fields("SortOrder") = l Then
                        If fc > 0 Then s = s & "," & vbCrLf & vbTab
                        Select Case .Fields("FieldAction")
                            Case 0
                                s = s & .Fields("FieldName")
                            Case 1
                                s = s & "SUM(" & .Fields("FieldName") & ")"
                            Case 2
                                s = s & "COUNT(" & .Fields("FieldName") & ")"
                            Case 3
                                s = s & "MIN(" & .Fields("FieldName") & ")"
                            Case 4
                                s = s & "MAX(" & .Fields("FieldName") & ")"
                            Case 5
                                s = s & "AVG(" & .Fields("FieldName") & ")"
                            Case 6
                                s = s & "DAY(" & .Fields("FieldName") & ")"
                            Case 7
                                s = s & "MONTH(" & .Fields("FieldName") & ")"
                            Case 8
                                s = s & "YEAR(" & .Fields("FieldName") & ")"
                        End Select
                        If .Fields("SortType") = 2 Then s = s & " desc"
                        fc = fc + 1
                    End If
                End If
                .MoveNext
            Loop
        Next l
    End With
    
    If fc > 0 Then x = x & " " & vbCrLf & "order by " & vbCrLf & vbTab & s
    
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
                Screen.MousePointer = vbHourglass
                rs.Open x, gDB, adOpenStatic, adLockOptimistic
                rsOpen = True
                Set .DataGrid1.DataSource = rs
                .Caption = "Total Booking Summary Records=" & rs.RecordCount
                Screen.MousePointer = vbNormal
                .Show vbModal, Me
                Me.Refresh
            End With
        Case 2
            Set f2 = New frmQryToText
            With f2
                .txtQTxt = Me.txtSQL
                .Show vbModal, Me
                Me.Refresh
            End With
    End Select
    
RI_END:
    On Error Resume Next
    Screen.MousePointer = vbNormal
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
    MsgBox Err.Description, , "Error: " & Err.Number
    GoTo RI_END
End Sub
Private Sub cmdSelDef_Click()
    Dim i       As Integer
    Dim x       As String
    With Me.lstFlds
        For i = 0 To .ListCount - 1
            x = UCase(.List(i))
            If _
                right$(x, 3) = "_ID" Or _
                right$(x, 5) = "_CODE" Or _
                x = "PCKG_TYPE" Or _
                x = "PRICEF" Or x = "TAXES" Or x = "SEA" Or x = "RAIL" Or _
                x = "AIR" Or x = "PROFIT" Or x = "TAX" Or x = "COST" Then
                If x <> "CREATOR_ID" Then
                    .selected(i) = False
                Else
                    .selected(i) = True
                End If
            Else
                .selected(i) = True
            End If
        Next i
    End With
    LoadFieldOrder
End Sub
Private Sub LoadFieldOrder()

    Dim i       As Integer
    Dim j       As Long
    
    Me.lstSelFlds.clear
    Me.lstSelOrder.clear
    
    Set drRS = New ADODB.Recordset
    With drRS
        .Fields.Append "FieldName", adVarChar, 255, adFldMayBeNull
        .Fields.Append "UseField", adInteger, 4, adFldMayBeNull
        .Fields.Append "FieldAs", adVarChar, 255, adFldMayBeNull
        .Fields.Append "SortType", adInteger, 4, adFldMayBeNull
        .Fields.Append "SortOrder", adInteger, 4, adFldMayBeNull
        .Fields.Append "FieldAction", adInteger, 4, adFldMayBeNull
        .Fields.Append "RowCounter", adInteger, 4, adFldMayBeNull
        .Open
    End With
    
    With Me.lstFlds
        For i = 0 To .ListCount - 1
            If .selected(i) Then
                Me.lstSelFlds.AddItem .List(i)

                drRS.AddNew
                drRS.Fields("FieldName") = .List(i)
                drRS.Fields("UseField") = 1
                drRS.Fields("FieldAs") = .List(i)
                drRS.Fields("SortType") = 0
                drRS.Fields("SortOrder") = 0
                drRS.Fields("FieldAction") = 0
                drRS.Fields("RowCounter") = 0
                drRS.Update

            End If
        Next i
        j = drRS.RecordCount
    End With
    
    With drRS
        If Not .EOF Then
            .MoveFirst
            Do Until .EOF
                .Fields("RowCounter") = j
                .Update
                .MoveNext
            Loop
            .MoveFirst
        End If
    End With

    With Me.DataRepeater1
        Set .DataSource = drRS
    End With
LFO_END:
    Exit Sub
End Sub
Private Sub LoadDR()

    Dim i       As Integer
    Dim j       As Long
    
    Set drRS = Nothing
    If Me.lstSelOrder.ListCount < 1 Then GoTo LDR_END
    
    Set drRS = New ADODB.Recordset
    With drRS
        .Fields.Append "FieldName", adVarChar, 255, adFldMayBeNull
        .Fields.Append "UseField", adInteger, 4, adFldMayBeNull
        .Fields.Append "FieldAs", adVarChar, 255, adFldMayBeNull
        .Fields.Append "SortType", adInteger, 4, adFldMayBeNull
        .Fields.Append "SortOrder", adInteger, 4, adFldMayBeNull
        .Fields.Append "FieldAction", adInteger, 4, adFldMayBeNull
        .Fields.Append "RowCounter", adInteger, 4, adFldMayBeNull
        .Open
    End With
    
    With Me.lstSelOrder
        For i = 0 To .ListCount - 1
            drRS.AddNew
            drRS.Fields("FieldName") = .List(i)
            drRS.Fields("UseField") = 1
            drRS.Fields("FieldAs") = .List(i)
            drRS.Fields("SortType") = 0
            drRS.Fields("SortOrder") = 0
            drRS.Fields("FieldAction") = 0
            drRS.Fields("RowCounter") = 0
            drRS.Update
        Next i
        j = drRS.RecordCount
    End With
    
    With drRS
        .MoveFirst
        Do Until .EOF
            .Fields("RowCounter") = j
            .Update
            .MoveNext
        Loop
        .MoveFirst
    End With

    With Me.DataRepeater1
        Set .DataSource = drRS
    End With

LDR_END:
    Exit Sub
End Sub
Private Sub Form_Load()
    Dim x   As String
    Dim i   As Integer
    
    Me.width = fMinWidth
    Me.height = fMinHeight
    
    With Me.TabStrip1
        .Tabs.clear
        .Tabs.Add 1, "DATES", "General Selections"
        .Tabs.Add 2, "CUST", "Customer"
        .Tabs.Add 3, "PROD", "Product"
        .Tabs.Add 4, "STATE", "Country/State"
        .Tabs.Add 5, "OFFICE", "Office/Department"
        .Tabs.Add 6, "IND", "Individual Customers"
        .Tabs.Add 7, "OUT", "Output Fields"
        .Tabs.Add 8, "DISP", "Field Order"
        .Tabs.Add 9, "RUN", "SQL"
        For i = Me.frameTabs.LBound To Me.frameTabs.UBound
            Me.frameTabs(i).Caption = ""
            Me.frameTabs(i).BorderStyle = 0
            Me.frameTabs(i).left = .ClientLeft
            Me.frameTabs(i).width = .ClientWidth
            Me.frameTabs(i).height = .ClientHeight
            Me.frameTabs(i).top = .ClientTop
        Next i
    End With
           
    x = "PROVIDER=MSDASQL;DSN=ODW;UID=;PWD=;"
    Me.ctlGetCustSelections1.ConnectionString = x
    Me.ctlGetProdSelections1.ConnectionString = x
    Me.ctlGetCtryStateSelections1.ConnectionString = x
    Me.ctlGetOfficeDept1.ConnectionString = x
    Me.ctlGetIndCust1.ConnectionString = x
    
    LoadRowsetCombo
    LoadFields
    Me.lstFlds.ListIndex = 0
    cmdSelDef_Click
    Me.chkUse(0) = 1
    Me.chkUse(1) = 1
    Me.chkUse(2) = 0
    Me.chkUse(3) = 0
    Me.chkUse(4) = 0
    Me.optQType(0) = True
    Me.optQType(1) = False
    Me.optQType(2) = False
    SetVisFrame "DATES"
End Sub
Private Sub LoadFields()
    Dim tRS             As ADODB.Recordset
    Dim tRSOpen         As Boolean
    Dim f               As ADODB.Field
    
    On Error Resume Next
    
    Set tRS = New ADODB.Recordset
    tRS.Open "select * from " & GetRowsetName() & " where trip_id < 0", _
            gDB, adOpenForwardOnly, adLockReadOnly
    Me.lstFlds.clear
    With tRS
        For Each f In .Fields
            Me.lstFlds.AddItem f.Name
        Next
        tRS.Close
    End With
    Set tRS = Nothing
End Sub
Private Sub Form_Resize()
    Dim i       As Integer
    
    On Error Resume Next
    
    If Me.height < fMinHeight Then Me.height = fMinHeight
    If Me.width < fMinWidth Then Me.width = fMinWidth
    
    With Me.TabStrip1
        .top = Me.ScaleTop
        .height = Me.ScaleHeight
        .width = Me.ScaleWidth
        .left = Me.ScaleLeft
        For i = Me.frameTabs.LBound To Me.frameTabs.UBound
            Me.frameTabs(i).Caption = ""
            Me.frameTabs(i).BorderStyle = 0
            Me.frameTabs(i).left = .ClientLeft
            Me.frameTabs(i).width = .ClientWidth
            Me.frameTabs(i).height = .ClientHeight
            Me.frameTabs(i).top = .ClientTop
        Next i
    End With
    With Me.ctlGetCustSelections1
        .top = 0
        .height = Me.frameTabs(1).height - 50
        .width = Me.frameTabs(1).width - 50
        .left = 0
    End With
    With Me.ctlGetProdSelections1
        .top = 0
        .height = Me.frameTabs(1).height - 50
        .width = Me.frameTabs(1).width - 50
        .left = 0
    End With
    With Me.ctlGetCtryStateSelections1
        .top = 0
        .height = Me.frameTabs(1).height - 50
        .width = Me.frameTabs(1).width - 50
        .left = 0
    End With
    With Me.ctlGetOfficeDept1
        .top = 0
        .height = Me.frameTabs(1).height - 50
        .width = Me.frameTabs(1).width - 50
        .left = 0
    End With
    With Me.lstFlds
        .height = Me.frameTabs(1).height - (Me.cmdAllFlds.top + Me.cmdAllFlds.height + 50)
        .width = Me.frameTabs(1).width - 50
        .left = 0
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
    i = 1
End Sub
Private Sub objRepCtl_FieldAsChange()
    Dim i   As Integer
    i = 1
End Sub
Private Sub objRepCtl_FieldNameChange()
    Dim i   As Integer
    i = 1
End Sub
Private Sub objRepCtl_RowCounterChange()
    Dim i   As Integer
    i = 1
End Sub
Private Sub objRepCtl_SortOrderChange()
    Dim i   As Integer
    i = 1
End Sub
Private Sub objRepCtl_SortTypeChange()
    Dim i   As Integer
    i = 1
End Sub
Private Sub objRepCtl_UseFieldChange()
    Dim i   As Integer
    i = 1
End Sub
Private Sub TabStrip1_Click()
    SetVisFrame Me.TabStrip1.SelectedItem.key
End Sub
Private Sub SetVisFrame(sKey As String)
    
    Dim i       As Integer
    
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
    End Select
End Sub
Private Sub LoadRowsetCombo()

    Dim rsOpen      As Boolean
    Dim rs          As ADODB.Recordset
    Dim x           As String
    Dim f           As ADODB.Field
    Dim osp         As Integer
    
    rsOpen = False
    osp = Screen.MousePointer
    Screen.MousePointer = vbHourglass
    
    Me.cmbRowset.clear
    Set rs = New ADODB.Recordset
    Set whQRS = New ADODB.Recordset
    x = "select * from vw_WarehouseQueries order by whQ_DisplayName"
    rs.Open x, gDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs
        For Each f In .Fields
            whQRS.Fields.Append f.Name, f.Type, f.DefinedSize, adFldMayBeNull
        Next
        whQRS.Open
        Do Until .EOF
            whQRS.AddNew
            For Each f In .Fields
                whQRS.Fields(f.Name).Value = f.Value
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
    Screen.MousePointer = osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LRC_ERR:
    MsgBox Err.Description, vbCritical, "Error: " & Err.Number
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
    MsgBox Err.Description, vbCritical, "Error: " & Err.Number
    GoTo GRN_END
End Function
