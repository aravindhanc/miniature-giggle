VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form frmSelTest2 
   Caption         =   "Product"
   ClientHeight    =   4545
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6915
   LinkTopic       =   "Form1"
   ScaleHeight     =   4545
   ScaleWidth      =   6915
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame frameCust 
      Caption         =   "0"
      Height          =   1815
      Index           =   0
      Left            =   240
      TabIndex        =   16
      Top             =   1920
      Width           =   3495
      Begin VB.ListBox lstSel 
         Height          =   960
         Index           =   0
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   19
         Top             =   720
         Width           =   3255
      End
      Begin VB.CommandButton cmdSelAll 
         Caption         =   "Select All"
         Height          =   375
         Index           =   0
         Left            =   240
         TabIndex        =   18
         Top             =   240
         Width           =   1095
      End
      Begin VB.CommandButton cmdClearAll 
         Caption         =   "Clear Selections"
         Height          =   375
         Index           =   0
         Left            =   1560
         TabIndex        =   17
         Top             =   240
         Width           =   1575
      End
   End
   Begin VB.Frame frameCust 
      Caption         =   "1"
      Height          =   1815
      Index           =   1
      Left            =   1440
      TabIndex        =   12
      Top             =   2280
      Width           =   3495
      Begin VB.CommandButton cmdClearAll 
         Caption         =   "Clear Selections"
         Height          =   375
         Index           =   1
         Left            =   1560
         TabIndex        =   15
         Top             =   240
         Width           =   1575
      End
      Begin VB.CommandButton cmdSelAll 
         Caption         =   "Select All"
         Height          =   375
         Index           =   1
         Left            =   240
         TabIndex        =   14
         Top             =   240
         Width           =   1095
      End
      Begin VB.ListBox lstSel 
         Height          =   960
         Index           =   1
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   13
         Top             =   720
         Width           =   3255
      End
   End
   Begin VB.Frame frameCust 
      Caption         =   "2"
      Height          =   1815
      Index           =   2
      Left            =   1440
      TabIndex        =   8
      Top             =   2280
      Width           =   3495
      Begin VB.ListBox lstSel 
         Height          =   960
         Index           =   2
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   11
         Top             =   720
         Width           =   3255
      End
      Begin VB.CommandButton cmdSelAll 
         Caption         =   "Select All"
         Height          =   375
         Index           =   2
         Left            =   240
         TabIndex        =   10
         Top             =   240
         Width           =   1095
      End
      Begin VB.CommandButton cmdClearAll 
         Caption         =   "Clear Selections"
         Height          =   375
         Index           =   2
         Left            =   1560
         TabIndex        =   9
         Top             =   240
         Width           =   1575
      End
   End
   Begin VB.Frame frameCust 
      Caption         =   "3"
      Height          =   1815
      Index           =   3
      Left            =   1800
      TabIndex        =   4
      Top             =   1920
      Width           =   3495
      Begin VB.ListBox lstSel 
         Height          =   960
         Index           =   3
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   7
         Top             =   720
         Width           =   3255
      End
      Begin VB.CommandButton cmdSelAll 
         Caption         =   "Select All"
         Height          =   375
         Index           =   3
         Left            =   240
         TabIndex        =   6
         Top             =   240
         Width           =   1095
      End
      Begin VB.CommandButton cmdClearAll 
         Caption         =   "Clear Selections"
         Height          =   375
         Index           =   3
         Left            =   1560
         TabIndex        =   5
         Top             =   240
         Width           =   1575
      End
   End
   Begin VB.Frame frameCust 
      Caption         =   "4"
      Height          =   1815
      Index           =   4
      Left            =   600
      TabIndex        =   0
      Top             =   2280
      Width           =   3495
      Begin VB.ListBox lstSel 
         Height          =   960
         Index           =   4
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   3
         Top             =   720
         Width           =   3255
      End
      Begin VB.CommandButton cmdSelAll 
         Caption         =   "Select All"
         Height          =   375
         Index           =   4
         Left            =   240
         TabIndex        =   2
         Top             =   240
         Width           =   1095
      End
      Begin VB.CommandButton cmdClearAll 
         Caption         =   "Clear Selections"
         Height          =   375
         Index           =   4
         Left            =   1560
         TabIndex        =   1
         Top             =   240
         Width           =   1575
      End
   End
   Begin MSComctlLib.TabStrip TabStrip1 
      Height          =   2295
      Left            =   0
      TabIndex        =   20
      Top             =   0
      Width           =   5055
      _ExtentX        =   8916
      _ExtentY        =   4048
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   1
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmSelTest2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim fLoading            As Boolean

Private Sub cmdClearAll_Click(Index As Integer)
    Dim i   As Integer
    For i = 0 To Me.lstSel(Index).ListCount - 1
        Me.lstSel(Index).Selected(i) = False
    Next i
End Sub
Private Sub cmdSelAll_Click(Index As Integer)
    Dim i   As Integer
    For i = 0 To Me.lstSel(Index).ListCount - 1
        Me.lstSel(Index).Selected(i) = True
    Next i
End Sub
Private Sub Form_Load()

    fLoading = True
    With Me.TabStrip1
        .Tabs.Clear
        .Tabs.Add 1, "BRAND", "Brand"
        .Tabs.Add 2, "TMKT", "Tour Market"
        .Tabs.Add 3, "PTYP", "Package Type"
        .Tabs.Add 4, "CLASS", "Tour Class"
    End With
    LoadRSFrame -1
    ShowVisFrame "BRAND"
    fLoading = False
End Sub
Private Sub Form_Resize()
    On Error Resume Next
    Dim i   As Integer
    With Me.TabStrip1
        .Left = Me.ScaleLeft
        .Height = Me.ScaleHeight
        .Top = Me.ScaleTop
        .Width = Me.ScaleWidth
        Me.frameCust(0).Left = .ClientLeft
        Me.frameCust(0).Top = .ClientTop
        Me.frameCust(0).Width = .ClientWidth
        Me.frameCust(0).Height = .ClientHeight
    End With
    With Me.frameCust(0)
        .Caption = ""
        .BorderStyle = 0
        For i = 1 To Me.frameCust.UBound
            Me.frameCust(i).Left = .Left
            Me.frameCust(i).Top = .Top
            Me.frameCust(i).Width = .Width
            Me.frameCust(i).Height = .Height
            Me.frameCust(i).Caption = ""
            Me.frameCust(i).BorderStyle = 0
        Next i
    End With
    With Me.frameCust(0)
        For i = 0 To Me.lstSel.UBound
            Me.lstSel(i).Width = .Width - 120
            Me.lstSel(i).Height = .Height - (Me.cmdSelAll(i).Top + Me.cmdSelAll(i).Height + 50)
        Next i
    End With
End Sub
Private Sub lstSel_Click(Index As Integer)
    If Not fLoading Then LoadRSFrame Index
End Sub
Private Sub TabStrip1_Click()
    ShowVisFrame Me.TabStrip1.SelectedItem.Key
End Sub
Private Sub ShowVisFrame(sKey As String)
    Dim i   As Integer
    For i = Me.frameCust.LBound To Me.frameCust.UBound
        Me.frameCust(i).Visible = False
    Next i
    Select Case sKey
        Case "BRAND"
            Me.frameCust(0).Visible = True
        Case "TMKT"
            Me.frameCust(1).Visible = True
        Case "PTYP"
            Me.frameCust(2).Visible = True
        Case "CLASS"
            Me.frameCust(3).Visible = True
    End Select
End Sub
Private Sub LoadRSFrame(Index As Integer)

    Dim rs      As ADODB.Recordset
    Dim x       As String
    Dim w       As String
    Dim w1      As String
    Dim rsOpen  As Boolean
    Dim osp     As Integer
    Dim l       As Integer
    
    On Error GoTo LF_ERR
    fLoading = True
    osp = Screen.MousePointer
    Screen.MousePointer = vbHourglass
    
    For l = Index To Me.frameCust.UBound
        Select Case l
            Case -1
                If rsOpen Then
                    rsOpen = False
                    rs.Close
                End If
                Set rs = Nothing
                x = "select distinct brand_id,Brand from vw_ProductGroupings order by Brand"
                Set rs = New ADODB.Recordset
                rs.Open x, gConn, adOpenForwardOnly, adLockReadOnly
                rsOpen = True
                Me.lstSel(0).Clear
                With rs
                    Do Until .EOF
                        Me.lstSel(0).AddItem ![brand_id] & " - " & ![Brand]
                        .MoveNext
                    Loop
                    cmdSelAll_Click 0
                End With
            Case 0
                If rsOpen Then
                    rsOpen = False
                    rs.Close
                End If
                Set rs = Nothing
                x = "select distinct tour_market_id,TourMarket from vw_ProductGroupings"
                w = Load0Selections
                If Len(w) > 0 Then w = " where " & w
                w = w & " order by TourMarket"
                x = x & w
                Set rs = New ADODB.Recordset
                rs.Open x, gConn, adOpenForwardOnly, adLockReadOnly
                rsOpen = True
                Me.lstSel(1).Clear
                With rs
                    Do Until .EOF
                        Me.lstSel(1).AddItem ![tour_market_id] & " - " & ![TourMarket]
                        .MoveNext
                    Loop
                    cmdSelAll_Click 1
                End With
            Case 2
                If rsOpen Then
                    rsOpen = False
                    rs.Close
                End If
                Set rs = Nothing
                x = "select distinct tour_classification_id,TourClass from vw_ProductGroupings"
                
                w = Load0Selections
                w1 = Load1Selections
                If Len(w) > 0 And Len(w1) > 0 Then
                    w = w & " and " & w1
                Else
                    If Len(w1) > 0 Then w = w1
                End If
                w1 = Load2Selections
                If Len(w) > 0 And Len(w1) > 0 Then
                    w = w & " and " & w1
                Else
                    If Len(w1) > 0 Then w = w1
                End If
                If Len(w) > 0 Then w = " where " & w
                w = w & " order by TourClass"
                x = x & w
                Set rs = New ADODB.Recordset
                rs.Open x, gConn, adOpenForwardOnly, adLockReadOnly
                rsOpen = True
                Me.lstSel(3).Clear
                With rs
                    Do Until .EOF
                        Me.lstSel(3).AddItem ![tour_classification_id] & " - " & ![TourClass]
                        .MoveNext
                    Loop
                    cmdSelAll_Click 3
                End With
            Case 1
                If rsOpen Then
                    rsOpen = False
                    rs.Close
                End If
                Set rs = Nothing
                x = "select distinct pckg_type,PackageType from vw_ProductGroupings"
                
                w = Load0Selections
                w1 = Load1Selections
                If Len(w) > 0 And Len(w1) > 0 Then
                    w = w & " and " & w1
                Else
                    If Len(w1) > 0 Then w = w1
                End If
                If Len(w) > 0 Then w = " where " & w
                w = w & " order by PackageType"
                x = x & w
                Set rs = New ADODB.Recordset
                rs.Open x, gConn, adOpenForwardOnly, adLockReadOnly
                rsOpen = True
                Me.lstSel(2).Clear
                With rs
                    Do Until .EOF
                        Me.lstSel(2).AddItem ![pckg_type] & " - " & ![PackageType]
                        .MoveNext
                    Loop
                    cmdSelAll_Click 2
                End With
        End Select
    Next l
    
LF_END:
    On Error Resume Next
    fLoading = False
    Screen.MousePointer = osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LF_ERR:
    MsgBox Err.Description, , "Error: " & Err.Number
    GoTo LF_END
End Sub
Private Function Load0Selections() As String
    Dim i       As Integer
    Dim w       As String
    
    w = ""
    With Me.lstSel(0)
        If .SelCount <> .ListCount Then
            If .SelCount > 0 Then
                For i = 0 To .ListCount - 1
                    If Me.lstSel(0).Selected(i) Then
                        If w <> "" Then w = w & ","
                        w = w & Left$(Me.lstSel(0).List(i), InStr(1, Me.lstSel(0).List(i), " - ") - 1)
                    End If
                Next i
                w = "brand_id in (" & w & ")"
            End If
        End If
    End With
    
    Load0Selections = w
    
End Function
Private Function Load1Selections() As String
    Dim i       As Integer
    Dim w       As String
    
    w = ""
    With Me.lstSel(1)
        If .SelCount <> .ListCount Then
            If .SelCount > 0 Then
                For i = 0 To .ListCount - 1
                    If Me.lstSel(1).Selected(i) Then
                        If w <> "" Then w = w & ","
                        w = w & Left$(Me.lstSel(1).List(i), InStr(1, Me.lstSel(1).List(i), " - ") - 1)
                    End If
                Next i
                w = "tour_market_id in (" & w & ")"
            End If
        End If
    End With
    
    Load1Selections = w
    
End Function
Private Function Load2Selections() As String
    Dim i       As Integer
    Dim w       As String
    
    w = ""
    With Me.lstSel(2)
        If .SelCount <> .ListCount Then
            If .SelCount > 0 Then
                For i = 0 To .ListCount - 1
                    If Me.lstSel(2).Selected(i) Then
                        If w <> "" Then w = w & ","
                        w = w & Left$(Me.lstSel(2).List(i), InStr(1, Me.lstSel(2).List(i), " - ") - 1)
                    End If
                Next i
                w = "pckg_type in (" & w & ")"
            End If
        End If
    End With
    
    Load2Selections = w
    
End Function
