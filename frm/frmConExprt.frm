VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmConExprt 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Export Contracts"
   ClientHeight    =   4815
   ClientLeft      =   2985
   ClientTop       =   1695
   ClientWidth     =   7800
   ClipControls    =   0   'False
   ForeColor       =   &H80000008&
   Icon            =   "frmConExprt.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   4815
   ScaleWidth      =   7800
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Tag             =   "Company"
   Begin VB.PictureBox picNav 
      Align           =   2  'Align Bottom
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   570
      Left            =   0
      ScaleHeight     =   570
      ScaleWidth      =   7800
      TabIndex        =   42
      Top             =   4245
      Width           =   7800
      Begin VB.CommandButton cmdNav 
         Caption         =   "&Finish"
         Height          =   312
         Index           =   4
         Left            =   6600
         MaskColor       =   &H00000000&
         TabIndex        =   47
         Tag             =   "104"
         Top             =   120
         Width           =   1092
      End
      Begin VB.CommandButton cmdNav 
         Caption         =   "&Next >"
         Height          =   312
         Index           =   3
         Left            =   5280
         MaskColor       =   &H00000000&
         TabIndex        =   46
         Tag             =   "103"
         Top             =   120
         Width           =   1092
      End
      Begin VB.CommandButton cmdNav 
         Caption         =   "< &Back"
         Height          =   312
         Index           =   2
         Left            =   4080
         MaskColor       =   &H00000000&
         TabIndex        =   45
         Tag             =   "102"
         Top             =   120
         Width           =   1092
      End
      Begin VB.CommandButton cmdNav 
         Cancel          =   -1  'True
         Caption         =   "Cancel"
         Height          =   312
         Index           =   1
         Left            =   2760
         MaskColor       =   &H00000000&
         TabIndex        =   44
         Tag             =   "101"
         Top             =   120
         Width           =   1092
      End
      Begin VB.CommandButton cmdNav 
         Caption         =   "Help"
         Height          =   312
         Index           =   0
         Left            =   108
         MaskColor       =   &H00000000&
         TabIndex        =   43
         Tag             =   "100"
         Top             =   120
         Width           =   1092
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00808080&
         Index           =   3
         X1              =   0
         X2              =   7800
         Y1              =   0
         Y2              =   0
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00FFFFFF&
         Index           =   2
         X1              =   0
         X2              =   7800
         Y1              =   30
         Y2              =   30
      End
   End
   Begin VB.Frame fra 
      BorderStyle     =   0  'None
      Caption         =   "Select Contracts for Exporting"
      Height          =   4215
      Index           =   2
      Left            =   0
      TabIndex        =   41
      Top             =   0
      Width           =   7695
      Begin VB.Frame Frame3 
         Height          =   4095
         Left            =   120
         TabIndex        =   24
         Top             =   0
         Width           =   7575
         Begin VB.CheckBox chkWkend 
            Caption         =   "Include &Weekend Prices"
            Height          =   255
            Left            =   2280
            TabIndex        =   40
            Top             =   3600
            Width           =   3015
         End
         Begin VB.ListBox lstSel 
            Height          =   735
            Index           =   2
            Left            =   3960
            Style           =   1  'Checkbox
            TabIndex        =   33
            Top             =   1800
            Width           =   3375
         End
         Begin VB.ListBox lstSel 
            Height          =   735
            Index           =   1
            Left            =   240
            Style           =   1  'Checkbox
            TabIndex        =   30
            Top             =   1800
            Width           =   3375
         End
         Begin VB.ListBox lstSel 
            Height          =   735
            Index           =   0
            Left            =   240
            Style           =   1  'Checkbox
            TabIndex        =   27
            Top             =   720
            Width           =   7095
         End
         Begin VB.CommandButton btnAll 
            Caption         =   "Check All"
            Height          =   255
            Index           =   2
            Left            =   5520
            TabIndex        =   32
            Top             =   1560
            Width           =   855
         End
         Begin VB.CommandButton btnAll 
            Caption         =   "Check All"
            Height          =   255
            Index           =   1
            Left            =   1800
            TabIndex        =   29
            Top             =   1560
            Width           =   855
         End
         Begin VB.CommandButton btnAll 
            Caption         =   "Check All"
            Height          =   255
            Index           =   0
            Left            =   2520
            TabIndex        =   26
            Top             =   480
            Width           =   855
         End
         Begin VB.ComboBox cmbCur 
            Height          =   315
            Left            =   2280
            Style           =   2  'Dropdown List
            TabIndex        =   39
            Top             =   3120
            Width           =   3015
         End
         Begin MSComCtl2.DTPicker DTPick 
            Height          =   315
            Index           =   0
            Left            =   2280
            TabIndex        =   35
            Top             =   2640
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   556
            _Version        =   393216
            Format          =   62193667
            CurrentDate     =   36804
         End
         Begin MSComCtl2.DTPicker DTPick 
            Height          =   315
            Index           =   1
            Left            =   3960
            TabIndex        =   37
            Top             =   2640
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   556
            _Version        =   393216
            Format          =   62193667
            CurrentDate     =   36804
         End
         Begin VB.Label lbl 
            Caption         =   "Select a Selling Currency:"
            Height          =   255
            Index           =   10
            Left            =   240
            TabIndex        =   38
            Top             =   3120
            Width           =   1935
         End
         Begin VB.Label lbl 
            Caption         =   "Select Categories:"
            Height          =   255
            Index           =   9
            Left            =   3960
            TabIndex        =   31
            Top             =   1560
            Width           =   2895
         End
         Begin VB.Label lbl 
            Caption         =   "Select Guest Configurations:"
            Height          =   255
            Index           =   0
            Left            =   240
            TabIndex        =   25
            Top             =   480
            Width           =   2895
         End
         Begin VB.Label lbl 
            Caption         =   "Select Categories:"
            Height          =   255
            Index           =   8
            Left            =   240
            TabIndex        =   28
            Top             =   1560
            Width           =   2895
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "To:"
            Height          =   255
            Index           =   13
            Left            =   3600
            TabIndex        =   36
            Top             =   2640
            Width           =   255
         End
         Begin VB.Label lbl 
            Caption         =   "Select Date Range From:"
            Height          =   255
            Index           =   12
            Left            =   240
            TabIndex        =   34
            Top             =   2640
            Width           =   2055
         End
      End
   End
   Begin VB.Frame fra 
      BorderStyle     =   0  'None
      Caption         =   "Select Contracts for Exporting"
      Height          =   4215
      Index           =   1
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   7695
      Begin VB.Frame fraCon 
         Caption         =   "Search for Contracts by"
         Height          =   1095
         Left            =   120
         TabIndex        =   8
         Top             =   120
         Width           =   7335
         Begin VB.CommandButton btnSearch 
            Caption         =   "Search"
            Height          =   255
            Left            =   3240
            TabIndex        =   13
            Top             =   600
            Width           =   735
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   1
            Left            =   360
            TabIndex        =   12
            Top             =   600
            Width           =   2655
         End
         Begin VB.OptionButton optCon 
            Caption         =   "City"
            Height          =   255
            Index           =   2
            Left            =   2520
            TabIndex        =   11
            Top             =   240
            Width           =   615
         End
         Begin VB.ComboBox cmbType 
            Height          =   315
            Left            =   4320
            Style           =   2  'Dropdown List
            TabIndex        =   15
            Top             =   600
            Width           =   2655
         End
         Begin VB.OptionButton optCon 
            Caption         =   "Name"
            Height          =   255
            Index           =   1
            Left            =   1560
            TabIndex        =   10
            Top             =   240
            Width           =   735
         End
         Begin VB.OptionButton optCon 
            Caption         =   "Contract #"
            Height          =   255
            Index           =   0
            Left            =   360
            TabIndex        =   9
            Top             =   240
            Value           =   -1  'True
            Width           =   1095
         End
         Begin VB.Label lbl 
            Caption         =   "Select a Contract Type:"
            Height          =   255
            Index           =   1
            Left            =   4320
            TabIndex        =   14
            Top             =   240
            Width           =   1815
         End
      End
      Begin VB.CommandButton btnOpt 
         Caption         =   "<<"
         Height          =   255
         Index           =   3
         Left            =   3360
         TabIndex        =   21
         Top             =   3240
         Width           =   735
      End
      Begin VB.CommandButton btnOpt 
         Caption         =   "<"
         Height          =   255
         Index           =   2
         Left            =   3360
         TabIndex        =   20
         Top             =   2880
         Width           =   735
      End
      Begin VB.CommandButton btnOpt 
         Caption         =   ">>"
         Height          =   255
         Index           =   1
         Left            =   3360
         TabIndex        =   19
         Top             =   2160
         Width           =   735
      End
      Begin VB.CommandButton btnOpt 
         Caption         =   ">"
         Height          =   255
         Index           =   0
         Left            =   3360
         TabIndex        =   18
         Top             =   1800
         Width           =   735
      End
      Begin MSFlexGridLib.MSFlexGrid grdAll 
         Height          =   2175
         Left            =   120
         TabIndex        =   17
         Tag             =   "0"
         Top             =   1560
         Width           =   3015
         _ExtentX        =   5318
         _ExtentY        =   3836
         _Version        =   393216
         Cols            =   3
         SelectionMode   =   1
         AllowUserResizing=   3
      End
      Begin MSFlexGridLib.MSFlexGrid grdCon 
         Height          =   2175
         Left            =   4440
         TabIndex        =   23
         Tag             =   "0"
         Top             =   1560
         Width           =   3015
         _ExtentX        =   5318
         _ExtentY        =   3836
         _Version        =   393216
         Cols            =   3
         SelectionMode   =   1
         AllowUserResizing=   3
      End
      Begin VB.Label lbl 
         Caption         =   "Contracts Selected for Export:"
         Height          =   255
         Index           =   7
         Left            =   4440
         TabIndex        =   22
         Top             =   1320
         Width           =   3015
      End
      Begin VB.Label lbl 
         Caption         =   "Available Contracts:"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   16
         Top             =   1320
         Width           =   3015
      End
   End
   Begin VB.Frame fra 
      BorderStyle     =   0  'None
      Height          =   4215
      Index           =   0
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   7695
      Begin VB.Frame Frame1 
         Caption         =   "Select an Export Destination"
         Height          =   1335
         Left            =   1560
         TabIndex        =   3
         Top             =   1680
         Width           =   4695
         Begin VB.OptionButton opt 
            Caption         =   "Export to HTML with Reservation Hyperlink"
            Height          =   255
            Index           =   2
            Left            =   480
            TabIndex        =   6
            Top             =   960
            Width           =   3495
         End
         Begin VB.OptionButton opt 
            Caption         =   "Export to HTML"
            Height          =   255
            Index           =   1
            Left            =   480
            TabIndex        =   5
            Top             =   600
            Width           =   1575
         End
         Begin VB.OptionButton opt 
            Caption         =   "Export to Excel"
            Height          =   255
            Index           =   0
            Left            =   480
            TabIndex        =   4
            Top             =   240
            Value           =   -1  'True
            Width           =   1575
         End
      End
      Begin VB.Label lbl 
         Caption         =   "This wizard helps you export contract prices to an outside source."
         Height          =   495
         Index           =   4
         Left            =   1560
         TabIndex        =   2
         Top             =   1200
         Width           =   5415
      End
      Begin VB.Label lbl 
         Caption         =   "Welcome to the Contract Export Wizard"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Index           =   3
         Left            =   1560
         TabIndex        =   1
         Top             =   480
         Width           =   5415
      End
   End
   Begin VB.Frame fra 
      BorderStyle     =   0  'None
      Height          =   4215
      Index           =   3
      Left            =   120
      TabIndex        =   48
      Top             =   0
      Width           =   7695
      Begin MSComDlg.CommonDialog CMD1 
         Left            =   840
         Top             =   2280
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
      Begin VB.Frame fraWeb 
         Caption         =   "Save As"
         Height          =   1455
         Left            =   1560
         TabIndex        =   51
         Top             =   1800
         Width           =   5295
         Begin VB.CommandButton cmdCD 
            Caption         =   "..."
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   4320
            TabIndex        =   54
            Top             =   720
            Width           =   375
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   0
            Left            =   480
            MaxLength       =   40
            TabIndex        =   53
            Top             =   720
            Width           =   3735
         End
         Begin VB.Label lbl 
            Caption         =   "Please Enter a File Name:"
            Height          =   255
            Index           =   11
            Left            =   480
            TabIndex        =   52
            Top             =   480
            Width           =   3735
         End
      End
      Begin VB.Label lbl 
         Caption         =   "Export Wizard Complete"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Index           =   6
         Left            =   1560
         TabIndex        =   50
         Top             =   480
         Width           =   5415
      End
      Begin VB.Label lbl 
         Caption         =   "Click Finish to begin exporting prices. "
         Height          =   735
         Index           =   5
         Left            =   1560
         TabIndex        =   49
         Top             =   1080
         Width           =   5415
      End
   End
End
Attribute VB_Name = "frmConExprt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Integer
Dim step_no As Integer

Const totSteps As Integer = 4
Dim txtStep(totSteps) As String

Private Function getCol(desc As String, obj As Object)
Dim done As Boolean
Dim i As Integer

    done = False
    i = 1
    Do Until done = True
        i = i + 1
        If obj.Worksheets("RD").Cells(3, i).Value = desc Or Len(Trim$(obj.Worksheets("RD").Cells(3, i).Value)) < 1 Then
            getCol = i
            obj.Worksheets("RD").Cells(3, i).Value = desc
            done = True
        End If
    Loop
    
End Function

Private Sub btnAll_Click(Index As Integer)
Dim i As Integer

    For i = 0 To lstSel(Index).ListCount - 1
        lstSel(Index).Selected(i) = True
    Next i
    
End Sub

Private Sub btnopt_Click(Index As Integer)
Dim i As Integer
Dim txtSQL$

    Select Case Index
    Case 0:     'Move 1 to Right
        grdAll.row = grdAll.rowsel
        grdAll.col = 1
        If grdAll.Text = "" Then Exit Sub
        If grdAll.RowData(grdAll.row) > 0 Then
            grdCon.AddItem "" & vbTab & grdAll.TextArray(grdAll.row * grdAll.Cols + 1) & vbTab & grdAll.TextArray(grdAll.row * grdAll.Cols + 2)
            grdCon.RowData(grdCon.Rows - 1) = grdAll.RowData(grdAll.row)
        End If
        For i = 1 To grdCon.Rows - 1
            If Not IsNumeric(grdCon.TextArray(1 * grdCon.Cols + 1)) Then
                grdCon.RemoveItem (1)
            End If
        Next i
        cmbType.enabled = False
        Call loadConDetail
        
    Case 1:     'Move all to Right
        grdAll.row = 1
        grdAll.col = 1
        If grdAll.Text = "" Then Exit Sub
        For i = 1 To grdAll.Rows - 1
            If grdAll.RowData(i) > 0 Then
                grdCon.AddItem "" & vbTab & grdAll.TextArray(i * grdAll.Cols + 1) & vbTab & grdAll.TextArray(i * grdAll.Cols + 2)
                grdCon.RowData(grdCon.Rows - 1) = grdAll.RowData(i)
            End If
        Next i
        For i = 1 To grdCon.Rows - 1
            If Not IsNumeric(grdCon.TextArray(1 * grdCon.Cols + 1)) Then
                grdCon.RemoveItem (1)
            End If
        Next i
        cmbType.enabled = False
        
    Case 2:     'Move 1 to Left
        If grdCon.RowData(grdCon.row) > 0 Then
            If grdCon.Rows = 2 Then
                Call CLEARGrid(grdCon, "ID" & vbTab & "Contract")
                cmbType.enabled = True
            Else
                grdCon.RemoveItem (grdCon.row)
            End If
        End If
        
    Case 3:     'Move all to Left
        Call CLEARGrid(grdCon, "ID" & vbTab & "Contract")
        cmbType.enabled = True
        
    End Select
    
End Sub

Private Sub btnSearch_Click()
    
    Call loadContracts
    
End Sub

Private Sub cmbType_Click()
Dim txtSQL$

    lstSel(0).clear
    lstSel(1).clear
    lstSel(2).clear
    
    'load boxes
    Select Case cmbType.ItemData(cmbType.ListIndex)
    Case 1:     'Hotel
        txtSQL$ = "SELECT guest_config_id, description FROM supplier_guest_config_view ORDER BY guest_config_id"
        Call LoadBox(lstSel(0), txtSQL$, 0)
        
        txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'HOTEL CATEGORY' AND id > 0"
        Call LoadBox(lstSel(1), txtSQL$, 0)

        txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'BOARD ARRANGEMENT' AND id > 0"
        Call LoadBox(lstSel(2), txtSQL$, 0)
        
    Case 2:     'Transfer
        lstSel(0).AddItem "Per Item"
        lstSel(0).ItemData(lstSel(0).NewIndex) = 1
        lstSel(0).AddItem "Per Person"
        lstSel(0).ItemData(lstSel(0).NewIndex) = 2
        
        txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'FIT PRICE CATEGORY' AND id > 0"
        Call LoadBox(lstSel(2), txtSQL$, 0)
        
    Case 3:     'Guide
        lstSel(0).AddItem "Per Item"
        lstSel(0).ItemData(lstSel(0).NewIndex) = 1
        lstSel(0).AddItem "Per Person"
        lstSel(0).ItemData(lstSel(0).NewIndex) = 2
        
        txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'GUIDE CATEGORY' AND id > 0"
        Call LoadBox(lstSel(1), txtSQL$, 0)
        
        txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'FIT PRICE CATEGORY' AND id > 0"
        Call LoadBox(lstSel(2), txtSQL$, 0)
        
    Case 4:     'Bus
        lstSel(0).AddItem "Per Item"
        lstSel(0).ItemData(lstSel(0).NewIndex) = 1
        lstSel(0).AddItem "Per Person"
        lstSel(0).ItemData(lstSel(0).NewIndex) = 2
        
        txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'BUS CATEGORY' AND id > 0"
        Call LoadBox(lstSel(1), txtSQL$, 0)
                
        txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'FIT PRICE CATEGORY' AND id > 0"
        Call LoadBox(lstSel(2), txtSQL$, 0)
        
    Case 5:     'Misc
        lstSel(0).AddItem "Per Item"
        lstSel(0).ItemData(lstSel(0).NewIndex) = 1
        lstSel(0).AddItem "Per Person"
        lstSel(0).ItemData(lstSel(0).NewIndex) = 2
        
        txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'FIT PRICE CATEGORY' AND id > 0"
        Call LoadBox(lstSel(2), txtSQL$, 0)
        
    Case 8:     'F/O
        txtSQL$ = "SELECT guest_config_id, description FROM supplier_guest_config_view ORDER BY guest_config_id"
        Call LoadBox(lstSel(0), txtSQL$, 0)
        
    Case 10:    'Cruises
        txtSQL$ = "SELECT guest_config_id, description FROM supplier_guest_config_view ORDER BY guest_config_id"
        Call LoadBox(lstSel(0), txtSQL$, 0)
        
        txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'CRUISE CATEGORY' AND id > 0"
        Call LoadBox(lstSel(1), txtSQL$, 0)

        txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'BOARD ARRANGEMENT' AND id > 0"
        Call LoadBox(lstSel(2), txtSQL$, 0)
        
    Case 12:    'Rail
        txtSQL$ = "SELECT guest_config_id, description FROM supplier_guest_config_view ORDER BY guest_config_id"
        Call LoadBox(lstSel(0), txtSQL$, 0)
        
        txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'RAIL CATEGORY' AND id > 0"
        Call LoadBox(lstSel(1), txtSQL$, 0)

        txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'MEAL ARRANGEMENT' AND id > 0"
        Call LoadBox(lstSel(2), txtSQL$, 0)
        
    End Select
    
    Call loadContracts
    
End Sub

Private Sub cmdCD_Click()
    
    If opt(0).Value = True Then
        CMD1.Filename = txtItem(0).Text
        CMD1.DialogTitle = "Save As"
        CMD1.InitDir = "C:\"
        CMD1.Filter = "Excel Workbooks (*.xls)|*.xls"
        CMD1.ShowSave
    Else
        CMD1.Filename = txtItem(0).Text
        CMD1.DialogTitle = "Save As"
        CMD1.InitDir = "C:\"
        CMD1.Filter = "HTML Files (*.htm)|*.htm"
        CMD1.ShowSave
    End If
    If Len(CMD1.Filename) > 0 Then
        txtItem(0).Text = CMD1.Filename
    End If
    
End Sub

Private Sub cmdNav_Click(Index As Integer)
Dim txtSQL$
Dim i As Integer
Dim chkTrue As Boolean

    Select Case Index
    Case 0:     'Help
        'Add help
    
    Case 1:     'Cancel
        Unload Me
        
    Case 2:
        If step_no = totSteps - 1 And fraCon.Tag = 1 Then
            step_no = step_no - 2
        Else
            step_no = step_no - 1
        End If
        Call SetStep
        
    Case 3:     'Next
        If step_no = 1 Then
            txtSQL$ = "SELECT DISTINCT supplier_code FROM contract WHERE contract_id = " & grdCon.RowData(grdCon.row)
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                If RECSET(0)("supplier_code") = 9 Then
                    If step_no < totSteps - 1 Then
                        step_no = step_no + 2
                        fraCon.Tag = 1
                    End If
                Else
                    If step_no < totSteps - 1 Then
                        step_no = step_no + 1
                        fraCon.Tag = 0
                    End If
                End If
            End If
        Else
            If step_no < totSteps - 1 Then
                step_no = step_no + 1
            End If
        End If
        Call SetStep
        
    Case 4:     'Finish
        chkTrue = False
        For i = 0 To lstSel(0).ListCount - 1
            If lstSel(0).Selected(i) = True Then
                chkTrue = True
                Exit For
            End If
        Next
        If Not chkTrue Then
            step_no = 2
            Call SetStep
            Call MsgBox("You must Select a Guest Configuration", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        
        If Len(Trim$(txtItem(0).Text)) <= 0 Then
            Call MsgBox("Please enter a File Name.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
            
        If opt(0).Value = True Then
            Call ExportExcel
        ElseIf opt(1).Value = True Then
            Call ExportHTML(0)
        ElseIf opt(2).Value = True Then
            Call ExportHTML(1)
        End If
        
        LoadVBForm frmConfirm
        frmConfirm.Caption = "Export Contracts"
        frmConfirm.lblConfirm.Caption = "You have sucessfully exported your contracts."
        frmConfirm.Show vbModal
        
    End Select
    
End Sub

Private Sub ExportHTML(ByVal inLink As Integer)
Dim txtSQL$, iLoc$
Dim contract$, guest_config$, cat1$, cat2$, item_desc$, rval$
Dim guest_desc() As String
Dim i As Long
Dim lastCon As Long
Dim lastSup As Long
Dim j As Integer
Dim k As Integer
Dim l As Integer
Dim lastGuest As Integer
Dim lastRoom As Integer
Dim lastCode As Integer
Dim lastMin As Integer
Dim lastMax As Integer
Dim guest() As Integer
Dim stDate(), endDate() As Date
Dim priceArray() As Currency
Dim x&
Dim dateFound As Boolean

    i = FreeFile
    If Right$(txtItem(0).Text, 4) <> ".htm" Then
        txtItem(0).Text = txtItem(0).Text & ".htm"
    End If
    
    Open txtItem(0).Text For Output As #i
    
    Print #i, "<html>"
    Print #i, "<head>"
    Print #i, "<title>Package Prices</title>"
    Print #i, "</head>"
    Print #i, "<body>"

    'create guest_config string
    guest_config$ = ""
    ReDim guest(0)
    ReDim guest_desc(0)
    
    For j = 0 To lstSel(0).ListCount - 1
        If lstSel(0).Selected(j) = True Then
            ReDim Preserve guest(UBound(guest) + 1)
            guest(UBound(guest)) = lstSel(0).ItemData(j)
            
            ReDim Preserve guest_desc(UBound(guest_desc) + 1)
            guest_desc(UBound(guest_desc)) = lstSel(0).List(j)
            
            If Len(guest_config$) = 0 Then
                guest_config$ = lstSel(0).ItemData(j)
            Else
                guest_config$ = guest_config$ & ", " & lstSel(0).ItemData(j)
            End If
        End If
    Next j
    
    contract$ = ""
    For j = 1 To grdCon.Rows - 1
        If Val(grdCon.TextMatrix(j, 1)) > 0 Then
            If Len(contract$) = 0 Then
                contract$ = grdCon.TextMatrix(j, 1)
            Else
                contract$ = contract$ & ", " & grdCon.TextMatrix(j, 1)
            End If
        End If
    Next j

    'create cat1(room_type_id) string
    cat1$ = ""
    For j = 0 To lstSel(1).ListCount - 1
        If lstSel(1).Selected(j) = True Then
            If Len(cat1$) = 0 Then
                cat1$ = lstSel(1).ItemData(j)
            Else
                cat1$ = cat1$ & ", " & lstSel(1).ItemData(j)
            End If
        End If
    Next j
    
    'create cat2(code1) string
    cat2$ = ""
    For j = 0 To lstSel(2).ListCount - 1
        If lstSel(2).Selected(j) = True Then
            If Len(cat2$) = 0 Then
                cat2$ = lstSel(2).ItemData(j)
            Else
                cat2$ = cat2$ & ", " & lstSel(2).ItemData(j)
            End If
        End If
    Next j
    
    Select Case cmbType.ItemData(cmbType.ListIndex)
    Case 1: 'Hotel
        txtSQL$ = "SELECT contract_price_view.*, supplier.name + ' - ' + a.description + ' - ' + b.description AS item_desc FROM contract_price_view, supplier, lookup AS a, lookup AS b WHERE contract_price_view.supplier_id = supplier.supplier_id AND contract_price_view.room_type_id = a.id AND a.type = 'HOTEL CATEGORY' AND contract_price_view.code1 = b.id AND b.type = 'BOARD ARRANGEMENT' AND "
        txtSQL$ = txtSQL$ & "contract_id IN (" & contract$ & ") AND contract_price_view.guest_config_id IN (" & guest_config$ & ") AND sale_curr = '" & cmbCur.Text & "'"
        If Len(cat1$) > 0 Then
            txtSQL$ = txtSQL$ & " AND contract_price_view.room_type_id IN (" & cat1$ & ")"
        End If
        If Len(cat2$) > 0 Then
            txtSQL$ = txtSQL$ & " AND contract_price_view.code1 IN (" & cat2$ & ")"
        End If
        txtSQL$ = txtSQL$ & " ORDER BY contract_id, contract_price_view.supplier_id, room_type_id, code1, min_config, start_date, end_date"
    
    Case 2: 'Transfer
      txtSQL$ = "SELECT contract_price_view.*,contract.supplier_code, contract.description + ' - ' + a.description AS item_desc FROM contract_price_view, contract, lookup AS a WHERE contract_price_view.contract_id = contract.contract_id AND contract_price_view.code1 = a.id AND a.type = 'FIT PRICE CATEGORY' AND "
        txtSQL$ = txtSQL$ & "contract_price_view.contract_id IN (" & contract$ & ") AND contract_price_view.guest_config_id IN (" & guest_config$ & ") AND sale_curr = '" & cmbCur.Text & "'"
        If Len(cat1$) > 0 Then
            txtSQL$ = txtSQL$ & " AND contract_price_view.room_type_id IN (" & cat1$ & ")"
        End If
        If Len(cat2$) > 0 Then
            txtSQL$ = txtSQL$ & " AND contract_price_view.code1 IN (" & cat2$ & ")"
        End If
        txtSQL$ = txtSQL$ & " ORDER BY contract_price_view.contract_id, contract_price_view.supplier_id, room_type_id, min_config, code1, contract_price_view.start_date, contract_price_view.end_date"
        
    Case 3: 'Guide
         txtSQL$ = "SELECT contract_price_view.*,contract.supplier_code, contract.description + ' - ' + a.description AS item_desc FROM contract_price_view, contract, lookup AS a WHERE contract_price_view.contract_id = contract.contract_id AND contract_price_view.room_type_id = a.id AND a.type = 'GUIDE CATEGORY' AND "
        txtSQL$ = txtSQL$ & "contract_id IN (" & contract$ & ") AND contract_price_view.guest_config_id IN (" & guest_config$ & ") AND sale_curr = '" & cmbCur.Text & "'"
        If Len(cat1$) > 0 Then
            txtSQL$ = txtSQL$ & " AND contract_price_view.room_type_id IN (" & cat1$ & ")"
        End If
        If Len(cat2$) > 0 Then
            txtSQL$ = txtSQL$ & " AND contract_price_view.code1 IN (" & cat2$ & ")"
        End If
        txtSQL$ = txtSQL$ & " ORDER BY contract_price_view.contract_id, contract_price_view.supplier_id, room_type_id, min_config, code1, contract_price_view.start_date, contract_price_view.end_date"
        
    Case 4: 'Coach
        txtSQL$ = "SELECT contract_price_view.*,contract.supplier_code, contract.description + ' - ' + a.description AS item_desc FROM contract_price_view, contract, lookup AS a WHERE contract_price_view.contract_id = contract.contract_id AND contract_price_view.room_type_id = a.id AND a.type = 'BUS CATEGORY' AND "
        txtSQL$ = txtSQL$ & "contract_price_view.contract_id IN (" & contract$ & ") AND contract_price_view.guest_config_id IN (" & guest_config$ & ") AND sale_curr = '" & cmbCur.Text & "'"
        If Len(cat1$) > 0 Then
            txtSQL$ = txtSQL$ & " AND contract_price_view.room_type_id IN (" & cat1$ & ")"
        End If
        If Len(cat2$) > 0 Then
            txtSQL$ = txtSQL$ & " AND contract_price_view.code1 IN (" & cat2$ & ")"
        End If
        txtSQL$ = txtSQL$ & " ORDER BY contract_price_view.contract_id, contract_price_view.supplier_id, room_type_id, min_config, code1, contract_price_view.start_date, contract_price_view.end_date"
        
    Case 5: 'Misc
        txtSQL$ = "SELECT contract_price_view.*,contract.supplier_code, contract.description + ' - ' + a.description + ' - ' + b.description AS item_desc FROM contract_price_view, contract, lookup AS a, lookup AS b WHERE contract_price_view.contract_id = contract.contract_id AND contract_price_view.room_type_id = a.id AND a.type = 'MISC CATEGORY' AND contract_price_view.code1 = b.id AND b.type = 'FIT PRICE CATEGORY' AND "
        txtSQL$ = txtSQL$ & "contract_price_view.contract_id IN (" & contract$ & ") AND contract_price_view.guest_config_id IN (" & guest_config$ & ") AND sale_curr = '" & cmbCur.Text & "'"
        If Len(cat1$) > 0 Then
            txtSQL$ = txtSQL$ & " AND contract_price_view.room_type_id IN (" & cat1$ & ")"
        End If
        If Len(cat2$) > 0 Then
            txtSQL$ = txtSQL$ & " AND contract_price_view.code1 IN (" & cat2$ & ")"
        End If
        txtSQL$ = txtSQL$ & " ORDER BY contract_price_view.contract_id, contract_price_view.supplier_id, room_type_id, min_config, code1, contract_price_view.start_date, contract_price_view.end_date"
        
    Case 10: 'Cruise
         txtSQL$ = "SELECT contract_price_view.*,contract.supplier_code, supplier.name + ' - ' + a.description + ' - ' + b.description AS item_desc FROM contract_price_view, supplier, lookup AS a, lookup AS b WHERE contract_price_view.supplier_id = supplier.supplier_id AND contract_price_view.room_type_id = a.id AND a.type = 'CRUISE CATEGORY' AND contract_price_view.code1 = b.id AND b.type = 'BOARD ARRANGEMENT' AND "
        txtSQL$ = txtSQL$ & "contract_price_view.contract_id IN (" & contract$ & ") AND contract_price_view.guest_config_id IN (" & guest_config$ & ") AND sale_curr = '" & cmbCur.Text & "'"
        If Len(cat1$) > 0 Then
            txtSQL$ = txtSQL$ & " AND contract_price_view.room_type_id IN (" & cat1$ & ")"
        End If
        If Len(cat2$) > 0 Then
            txtSQL$ = txtSQL$ & " AND contract_price_view.code1 IN (" & cat2$ & ")"
        End If
        txtSQL$ = txtSQL$ & " ORDER BY contract_price_view.contract_id, contract_price_view.supplier_id, room_type_id, code1, min_config, contract_price_view.start_date, contract_price_view.end_date"
    
    Case 12: 'Rail
        txtSQL$ = "SELECT contract_price_view.*,contract.supplier_code, supplier.name + ' - ' + a.description + ' - ' + b.description AS item_desc FROM contract_price_view, supplier, lookup AS a, lookup AS b WHERE contract_price_view.supplier_id = supplier.supplier_id AND contract_price_view.room_type_id = a.id AND a.type = 'RAIL CATEGORY' AND contract_price_view.code1 = b.id AND b.type = 'MEAL ARRANGEMENT' AND "
        txtSQL$ = txtSQL$ & "contract_price_view.contract_id IN (" & contract$ & ") AND contract_price_view.guest_config_id IN (" & guest_config$ & ") AND sale_curr = '" & cmbCur.Text & "'"
        If Len(cat1$) > 0 Then
            txtSQL$ = txtSQL$ & " AND contract_price_view.room_type_id IN (" & cat1$ & ")"
        End If
        If Len(cat2$) > 0 Then
            txtSQL$ = txtSQL$ & " AND contract_price_view.code1 IN (" & cat2$ & ")"
        End If
        txtSQL$ = txtSQL$ & " ORDER BY contract_price_view.contract_id, contract_price_view.supplier_id, room_type_id, code1, contract_price_view.start_date, contract_price_view.end_date"
    
    End Select
    j = 0
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        lastCon = RECSET(0)("contract_id")
        lastSup = RECSET(0)("supplier_id")
        lastGuest = RECSET(0)("guest_config_id")
        lastRoom = RECSET(0)("room_type_id")
        lastCode = RECSET(0)("code1")
        lastMin = RECSET(0)("min_config")
        lastMax = RECSET(0)("max_config")
        If cmbType.ItemData(cmbType.ListIndex) = 1 Or cmbType.ItemData(cmbType.ListIndex) = 10 Or cmbType.ItemData(cmbType.ListIndex) = 12 Then
        item_desc = Trim$(RECSET(0)("item_desc")) & "-" & lastMin & "-" & lastMax & "-" & "Nts"
        Else
        item_desc = Trim$(RECSET(0)("item_desc")) & "-" & lastMin & "-" & lastMax & "-" & "Pax"
        End If
        ReDim stDate(0)
        ReDim endDate(0)
        ReDim priceArray(UBound(guest))
                       
        Print #i, "<table border=1 cellspacing=0 cellpadding=1>"
        Print #i, "<tr>"
        Print #i, "<td>" & item_desc$ & "</td>"
        For j = 1 To UBound(guest)
            Print #i, "<td>" & guest_desc(j) & "</td>"
        Next j
        Print #i, "</tr>"
        
                       
        Do Until RECSET(0).EOF
            If RECSET(0)("price") <> 0 Then
            If lastCon <> RECSET(0)("contract_id") Or lastSup <> RECSET(0)("supplier_id") Or lastRoom <> RECSET(0)("room_type_id") Or lastCode <> RECSET(0)("code1") Or lastMin <> RECSET(0)("min_config") Or lastMax <> RECSET(0)("max_config") Then
                
               '=============================
                Print #i, "<tr>"
                Print #i, "<td>"
                For j = 1 To UBound(stDate)
                    If j = 1 Then
                        If inLink = 1 Then
                            Print #i, "<a href=" & gWEBCONTRACT & ">" & Format(stDate(j), "mmm d") & "-" & Format(endDate(j), "mmm d yy") & "</a>"
                        Else
                            Print #i, Format(stDate(j), "mmm d") & "-" & Format(endDate(j), "mmm d yy")
                        End If
                    Else
                        If inLink = 1 Then
                            Print #i, "<a href=" & gWEBCONTRACT & ">" & Format(stDate(j), "mmm d") & "-" & Format(endDate(j), "mmm d") & "</a>"
                        Else
                            Print #i, "; " & Format(stDate(j), "mmm d") & "-" & Format(endDate(j), "mmm d")
                        End If
                    End If
                Next j
                Print #i, "</td>"
                    
                For j = 1 To UBound(guest)
                    If priceArray(j) <> 0 Then
                        Print #i, "<td>" & priceArray(j) & "</td>"
                    Else
                        Print #i, "<td></td>"
                    End If
                Next j
                Print #i, "</tr>"
                
                '====================
                Print #i, "</table>"
                Print #i, "<br>"
                
                Print #i, "<table border=1 cellspacing=0 cellpadding=1>"
                Print #i, "<tr>"
                If cmbType.ItemData(cmbType.ListIndex) = 1 Or cmbType.ItemData(cmbType.ListIndex) = 10 Or cmbType.ItemData(cmbType.ListIndex) = 12 Then
                Print #i, "<td>" & RECSET(0)("item_desc") & "-" & RECSET(0)("min_config") & "-" & RECSET(0)("max_config") & "-" & "Nts" & "</td>"
                Else
                Print #i, "<td>" & RECSET(0)("item_desc") & "-" & RECSET(0)("min_config") & "-" & RECSET(0)("max_config") & "-" & "Pax" & "</td>"
                End If
                For j = 1 To UBound(guest)
                    Print #i, "<td>" & guest_desc(j) & "</td>"
                Next j
                Print #i, "</tr>"
                
                ReDim stDate(0)
                ReDim endDate(0)
                ReDim priceArray(UBound(guest))
            End If
            End If
            For k = 1 To UBound(guest)
                If guest(k) = RECSET(0)("guest_config_id") Then
                    Exit For
                End If
            Next k
            
            If RECSET(0)("price") = priceArray(k) Or priceArray(k) = 0 Then
                If UBound(stDate) > 0 Then
                    dateFound = False
                    For j = 1 To UBound(stDate)
                        If RECSET(0)("start_date") = stDate(j) Or RECSET(0)("end_date") = endDate(j) Then
                            dateFound = True
                            Exit For
                        End If
                    Next j
                    If Not dateFound Then
                        ReDim Preserve stDate(UBound(stDate) + 1)
                        stDate(UBound(stDate)) = RECSET(0)("start_date")
                        ReDim Preserve endDate(UBound(endDate) + 1)
                        endDate(UBound(endDate)) = RECSET(0)("end_date")
                    End If
                    priceArray(k) = RECSET(0)("price")
                Else
                    ReDim Preserve stDate(1)
                    stDate(UBound(stDate)) = RECSET(0)("start_date")
                    ReDim Preserve endDate(1)
                    endDate(UBound(endDate)) = RECSET(0)("end_date")
                    priceArray(k) = RECSET(0)("price")
                End If
            Else
                Print #i, "<tr>"
                Print #i, "<td>"
                For j = 1 To UBound(stDate)
                    If j = 1 Then
                        If inLink = 1 Then
                            Print #i, "<a href=" & gWEBCONTRACT & ">" & Format(stDate(j), "mmm d") & "-" & Format(endDate(j), "mmm d yy") & "</a>"
                        Else
                            Print #i, Format(stDate(j), "mmm d") & "-" & Format(endDate(j), "mmm d yy")
                        End If
                    Else
                        If inLink = 1 Then
                            Print #i, "<a href=" & gWEBCONTRACT & ">" & Format(stDate(j), "mmm d") & "-" & Format(endDate(j), "mmm d") & "</a>"
                        Else
                            Print #i, "; " & Format(stDate(j), "mmm d") & "-" & Format(endDate(j), "mmm d")
                        End If
                    End If
                Next j
                Print #i, "</td>"
                
                For j = 1 To UBound(guest)
                    If priceArray(j) <> 0 Then
                        Print #i, "<td>" & priceArray(j) & "</td>"
                    Else
                        Print #i, "<td></td>"
                    End If
                Next j
                Print #i, "</tr>"
                ReDim stDate(1)
                stDate(1) = RECSET(0)("start_date")
                ReDim endDate(1)
                endDate(1) = RECSET(0)("end_date")
                ReDim priceArray(UBound(guest))
                If RECSET(0)("guest_config_id") = 1 Then
                     priceArray(1) = RECSET(0)("price")
                Else
                     priceArray(RECSET(0)("guest_config_id")) = RECSET(0)("price")
                End If
                
            End If
                    
            lastCon = RECSET(0)("contract_id")
            lastSup = RECSET(0)("supplier_id")
            lastGuest = RECSET(0)("guest_config_id")
            lastRoom = RECSET(0)("room_type_id")
            lastCode = RECSET(0)("code1")
            lastMin = RECSET(0)("min_config")
            lastMax = RECSET(0)("max_config")
            RECSET(0).MoveNext
        Loop
        Print #i, "<tr>"
        Print #i, "<td>"
        For j = 1 To UBound(stDate)
            If j = 1 Then
                Print #i, Format(stDate(j), "mmm d") & "-" & Format(endDate(j), "mmm d yy")
            Else
                Print #i, "; " & Format(stDate(j), "mmm d") & "-" & Format(endDate(j), "mmm d")
            End If
        Next j
        Print #i, "</td>"
        
        For j = 1 To UBound(guest)
            If priceArray(j) <> 0 Then
                Print #i, "<td>" & priceArray(j) & "</td>"
            Else
                Print #i, "<td></td>"
            End If
        Next j
        Print #i, "</tr>"
        Print #i, "</table>"
        
        If chkWkend.Value = vbChecked Then  'Print Weekend Rates
            RECSET(0).MoveFirst
            Print #i, "<br><p>Weekend Rates</p>"
            
            lastCon = RECSET(0)("contract_id")
            lastSup = RECSET(0)("supplier_id")
            lastGuest = RECSET(0)("guest_config_id")
            lastRoom = RECSET(0)("room_type_id")
            lastCode = RECSET(0)("code1")
            lastMin = RECSET(0)("min_config")
            lastMax = RECSET(0)("max_config")
            If cmbType.ItemData(cmbType.ListIndex) = 1 Or cmbType.ItemData(cmbType.ListIndex) = 10 Or cmbType.ItemData(cmbType.ListIndex) = 12 Then
            item_desc = Trim$(RECSET(0)("item_desc")) & "-" & lastMin & "-" & lastMax & "-" & "Nts"
            Else
            item_desc = Trim$(RECSET(0)("item_desc")) & "-" & lastMin & "-" & lastMax & "-" & "Pax"
            End If
            ReDim stDate(0)
            ReDim endDate(0)
            ReDim priceArray(UBound(guest))
                           
            Print #i, "<table border=1 cellspacing=0 cellpadding=1>"
            Print #i, "<tr>"
            Print #i, "<td>" & item_desc$ & "</td>"
            For j = 1 To UBound(guest)
                Print #i, "<td>" & guest_desc(j) & "</td>"
            Next j
            Print #i, "</tr>"
                    
            Do Until RECSET(0).EOF
           If RECSET(0)("wkend_price") <> 0 Then
            If lastCon <> RECSET(0)("contract_id") Or lastSup <> RECSET(0)("supplier_id") Or lastRoom <> RECSET(0)("room_type_id") Or lastCode <> RECSET(0)("code1") Or lastMin <> RECSET(0)("min_config") Or lastMax <> RECSET(0)("max_config") Then
                
                Print #i, "<tr>"
                Print #i, "<td>"
                For j = 1 To UBound(stDate)
                    If j = 1 Then
                        If inLink = 1 Then
                            Print #i, "<a href=" & gWEBCONTRACT & ">" & Format(stDate(j), "mmm d") & "-" & Format(endDate(j), "mmm d yy") & "</a>"
                        Else
                            Print #i, Format(stDate(j), "mmm d") & "-" & Format(endDate(j), "mmm d yy")
                        End If
                    Else
                        If inLink = 1 Then
                            Print #i, "<a href=" & gWEBCONTRACT & ">" & Format(stDate(j), "mmm d") & "-" & Format(endDate(j), "mmm d") & "</a>"
                        Else
                            Print #i, "; " & Format(stDate(j), "mmm d") & "-" & Format(endDate(j), "mmm d")
                        End If
                    End If
                Next j
                Print #i, "</td>"
                    
                For j = 1 To UBound(guest)
                    If priceArray(j) <> 0 Then
                        Print #i, "<td>" & priceArray(j) & "</td>"
                    Else
                        Print #i, "<td></td>"
                    End If
                Next j
                Print #i, "</tr>"
            
                Print #i, "</table>"
                Print #i, "<br>"
                
                Print #i, "<table border=1 cellspacing=0 cellpadding=1>"
                Print #i, "<tr>"
                If cmbType.ItemData(cmbType.ListIndex) = 1 Or cmbType.ItemData(cmbType.ListIndex) = 10 Or cmbType.ItemData(cmbType.ListIndex) = 12 Then
                Print #i, "<td>" & RECSET(0)("item_desc") & "-" & RECSET(0)("min_config") & "-" & RECSET(0)("max_config") & "-" & "Nts" & "</td>"
                Else
                Print #i, "<td>" & RECSET(0)("item_desc") & "-" & RECSET(0)("min_config") & "-" & RECSET(0)("max_config") & "-" & "Pax" & "</td>"
                End If
                For j = 1 To UBound(guest)
                    Print #i, "<td>" & guest_desc(j) & "</td>"
                Next j
                Print #i, "</tr>"
                
                ReDim stDate(0)
                ReDim endDate(0)
                ReDim priceArray(UBound(guest))
            End If
            End If

                
                For k = 1 To UBound(guest)
                    If guest(k) = RECSET(0)("guest_config_id") Then
                        Exit For
                    End If
                Next k
             If RECSET(0)("wkend_price") <> 0 Then
                If RECSET(0)("wkend_price") = priceArray(k) Or priceArray(k) = 0 Then
                    If UBound(stDate) > 0 Then
                        dateFound = False
                        For j = 1 To UBound(stDate)
                            If RECSET(0)("start_date") = stDate(j) Or RECSET(0)("end_date") = endDate(j) Then
                                dateFound = True
                                Exit For
                            End If
                        Next j
                        If Not dateFound Then
                            ReDim Preserve stDate(UBound(stDate) + 1)
                            stDate(UBound(stDate)) = RECSET(0)("start_date")
                            ReDim Preserve endDate(UBound(endDate) + 1)
                            endDate(UBound(endDate)) = RECSET(0)("end_date")
                        End If
                        priceArray(k) = RECSET(0)("wkend_price")
                    Else
                        ReDim Preserve stDate(1)
                        stDate(UBound(stDate)) = RECSET(0)("start_date")
                        ReDim Preserve endDate(1)
                        endDate(UBound(endDate)) = RECSET(0)("end_date")
                        priceArray(k) = RECSET(0)("wkend_price")
                        If RECSET(0)("guest_config_id") = 1 Then
                            priceArray(1) = RECSET(0)("price")
                        Else
                            priceArray(RECSET(0)("guest_config_id")) = RECSET(0)("price")
                        End If
                    End If
                Else
                    Print #i, "<tr>"
                    Print #i, "<td>"
                    For j = 1 To UBound(stDate)
                        If j = 1 Then
                            Print #i, Format(stDate(j), "mmm d") & "-" & Format(endDate(j), "mmm d yy")
                        Else
                            Print #i, "; " & Format(stDate(j), "mmm d") & "-" & Format(endDate(j), "mmm d")
                        End If
                    Next j
                    Print #i, "</td>"
                    
                    For j = 1 To UBound(guest)
                        If priceArray(j) <> 0 Then
                            Print #i, "<td>" & priceArray(j) & "</td>"
                        Else
                            Print #i, "<td></td>"
                        End If
                    Next j
                    Print #i, "</tr>"
                    ReDim stDate(1)
                    stDate(1) = RECSET(0)("start_date")
                    ReDim endDate(1)
                    endDate(1) = RECSET(0)("end_date")
                    ReDim priceArray(UBound(guest))
                End If
             End If
                lastCon = RECSET(0)("contract_id")
                lastSup = RECSET(0)("supplier_id")
                lastGuest = RECSET(0)("guest_config_id")
                lastRoom = RECSET(0)("room_type_id")
                lastCode = RECSET(0)("code1")
                lastMin = RECSET(0)("min_config")
                lastMax = RECSET(0)("max_config")
                RECSET(0).MoveNext
            Loop
            Print #i, "<tr>"
            Print #i, "<td>"
            For j = 1 To UBound(stDate)
                If j = 1 Then
                    Print #i, Format(stDate(j), "mmm d") & "-" & Format(endDate(j), "mmm d yy")
                Else
                    Print #i, "; " & Format(stDate(j), "mmm d") & "-" & Format(endDate(j), "mmm d")
                End If
            Next j
            Print #i, "</td>"
            
            For j = 1 To UBound(guest)
                If priceArray(j) <> 0 Then
                    Print #i, "<td>" & priceArray(j) & "</td>"
                Else
                    Print #i, "<td></td>"
                End If
            Next j
            Print #i, "</tr>"
        
        End If
    End If

    Print #i, "</body>"
    Print #i, "</html>"
    Close i

    'iLoc$ = GetAppName() & gWEBDIR & txtItem(0).Text & ".htm"
    iLoc$ = txtItem(0).Text
    
    'get exe name; strip off null at end; add internet address; execute
    rval$ = Space$(128)
    x& = FindExecutable(GetAppName() & gWEBDIR & "index.htm", "", rval$)
    rval$ = Left$(rval$, InStr(1, rval$, Chr$(0), 1) - 1)

    'check win version
    If Left$(GetWinVer(), 3) Like "3.1*" Then   '3.1 or 3.11
        x& = WinExec(rval$ & " " & iLoc$, 3)   'max w/focus
    Else
        x& = WinExec("""" & rval$ & """ " & iLoc$, 3)   'max w/focus
    End If

    If x& > 32 Then
        'Call msgbox("Export Complete.", vbExclamation, getapptitle)
    ElseIf x& = 16 Then
        Call MsgBox("Your WEB Browser Software is already running.  Only one copy at a time may be executed.", vbExclamation, GetAppTitle)
    Else
        Call MsgBox("Unable to launch WEB Browser Software.  Be sure a Browser Program is installed and registered with Windows.", vbExclamation, GetAppTitle)
    End If
    
End Sub

Private Sub Form_Activate()
        
    If Val(grdCon.TextMatrix(1, 1)) > 0 Then
        Call loadConDetail
    End If
    
End Sub

Private Sub Form_Load()
Dim txtSQL$
Dim i As Integer

    Loading = True
    
    txtStep(0) = "Step 1 - Select an Export Option"
    txtStep(1) = "Step 2 - Select Contracts to Export"
    txtStep(2) = "Step 3 - Select Guest Configurations to Export"
    txtStep(3) = "Final Step - Confirm Export"

    grdAll.ColWidth(0) = 0
    grdAll.ColWidth(1) = 750
    grdAll.TextArray(1) = "ID"
    grdAll.ColWidth(2) = 3000
    grdAll.TextArray(2) = "Contract"
    
    grdCon.ColWidth(0) = 0
    grdCon.ColWidth(1) = 750
    grdCon.TextArray(1) = "ID"
    grdCon.ColWidth(2) = 3000
    grdCon.TextArray(2) = "Contract"
    
    step_no = 0
    Call SetStep
    
    txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'CONTRACT TYPE' AND id NOT IN (0, 3, 6, 9, 11) ORDER BY description"
    Call LoadBox(cmbType, txtSQL$, 0)
    
    For i = 0 To 1
        dtPick(i).CustomFormat = gDateFmt
        dtPick(i).Value = Format(Now, gDateFmt)
    Next i
    
    fraCon.Tag = 0      'flag for air contracts
    txtItem(1).Text = ""
    Loading = False
                
End Sub

Private Sub loadContracts()
Dim txtSQL$
Dim rcds&

    If Loading Then Exit Sub
    
    If optCon(0).Value = True Then
        txtSQL$ = "SELECT contract_id, contract_id AS ID, description FROM contract WHERE contract_id = " & Val(txtItem(1).Text) & " ORDER BY description"
        Call LoadGrid(grdAll, txtSQL$, "ID" & vbTab & "Contract")
    ElseIf optCon(1).Value = True Then
        txtSQL$ = "SELECT contract_id, contract_id AS ID, description FROM contract WHERE description like '%" & FixQuote(txtItem(1).Text) & "%' AND supplier_code = " & cmbType.ItemData(cmbType.ListIndex) & " ORDER BY description"
        Call LoadGrid(grdAll, txtSQL$, "ID" & vbTab & "Contract")
    Else
        txtSQL$ = "SELECT contract_id, contract_id AS ID, description FROM contract, city WHERE contract.city_id = city.city_id AND city_name like '%" & FixQuote(txtItem(1).Text) & "%' AND supplier_code = " & cmbType.ItemData(cmbType.ListIndex) & " ORDER BY description"
        Call LoadGrid(grdAll, txtSQL$, "ID" & vbTab & "Contract")
    End If
    
End Sub
Private Sub grdAll_DblClick()

    Call btnopt_Click(0)
    
End Sub


Private Sub grdCon_DblClick()

    Call btnopt_Click(2)
    
End Sub

Private Sub ExportExcel()
Dim txtSQL$, iLoc$
Dim contract$, guest_config$, cat1$, cat2$, item_desc$, rval$
Dim guest_desc() As String
Dim i, lastCon, lastSup As Long
Dim j As Integer
Dim k As Integer
Dim l As Integer
Dim lastGuest As Integer
Dim lastRoom As Integer
Dim lastCode As Integer
Dim lastMin As Integer
Dim lastMax As Integer
Dim guest() As Integer
Dim stDate() As Date
Dim endDate() As Date
Dim priceArray() As Currency
Dim x&
Dim dateFound As Boolean
Dim fmtObj As Object
Dim rcds&
    
    On Error Resume Next
 
    Set fmtObj = CreateObject("excel.application")
    fmtObj.Workbooks.Add
    fmtObj.Visible = True

    'create guest_config string
    guest_config$ = ""
    ReDim guest(0)
    ReDim guest_desc(0)
    
    For j = 0 To lstSel(0).ListCount - 1
        If lstSel(0).Selected(j) = True Then
            ReDim Preserve guest(UBound(guest) + 1)
            guest(UBound(guest)) = lstSel(0).ItemData(j)
            
            ReDim Preserve guest_desc(UBound(guest_desc) + 1)
            guest_desc(UBound(guest_desc)) = lstSel(0).List(j)
            
            If Len(guest_config$) = 0 Then
                guest_config$ = lstSel(0).ItemData(j)
            Else
                guest_config$ = guest_config$ & ", " & lstSel(0).ItemData(j)
            End If
        End If
    Next j
    
    contract$ = ""
    For j = 1 To grdCon.Rows - 1
        If Val(grdCon.TextMatrix(j, 1)) > 0 Then
            If Len(contract$) = 0 Then
                contract$ = grdCon.TextMatrix(j, 1)
            Else
                contract$ = contract$ & ", " & grdCon.TextMatrix(j, 1)
            End If
        End If
    Next j

    'create cat1(room_type_id) string
    cat1$ = ""
    For j = 0 To lstSel(1).ListCount - 1
        If lstSel(1).Selected(j) = True Then
            If Len(cat1$) = 0 Then
                cat1$ = lstSel(1).ItemData(j)
            Else
                cat1$ = cat1$ & ", " & lstSel(1).ItemData(j)
            End If
        End If
    Next j
    
    'create cat2(code1) string
    cat2$ = ""
    For j = 0 To lstSel(2).ListCount - 1
        If lstSel(2).Selected(j) = True Then
            If Len(cat2$) = 0 Then
                cat2$ = lstSel(2).ItemData(j)
            Else
                cat2$ = cat2$ & ", " & lstSel(2).ItemData(j)
            End If
        End If
    Next j
    
    Select Case cmbType.ItemData(cmbType.ListIndex)
    Case 1: 'Hotel
        txtSQL$ = "SELECT contract_price_view.*, supplier.name + ' - ' + a.description + ' - ' + b.description AS item_desc FROM contract_price_view, supplier, lookup AS a, lookup AS b WHERE contract_price_view.supplier_id = supplier.supplier_id AND contract_price_view.room_type_id = a.id AND a.type = 'HOTEL CATEGORY' AND contract_price_view.code1 = b.id AND b.type = 'BOARD ARRANGEMENT' AND "
        txtSQL$ = txtSQL$ & "contract_id IN (" & contract$ & ") AND contract_price_view.guest_config_id IN (" & guest_config$ & ") AND sale_curr = '" & cmbCur.Text & "'"
        If Len(cat1$) > 0 Then
            txtSQL$ = txtSQL$ & " AND contract_price_view.room_type_id IN (" & cat1$ & ")"
        End If
        If Len(cat2$) > 0 Then
            txtSQL$ = txtSQL$ & " AND contract_price_view.code1 IN (" & cat2$ & ")"
        End If
        txtSQL$ = txtSQL$ & " ORDER BY contract_id, contract_price_view.supplier_id, room_type_id, code1, min_config, start_date, end_date"
    
    Case 2: 'Transfer
        txtSQL$ = "SELECT contract_price_view.*,contract.supplier_code, contract.description + ' - ' + a.description AS item_desc FROM contract_price_view, contract, lookup AS a WHERE contract_price_view.contract_id = contract.contract_id AND contract_price_view.code1 = a.id AND a.type = 'FIT PRICE CATEGORY' AND "
        txtSQL$ = txtSQL$ & "contract_price_view.contract_id IN (" & contract$ & ") AND contract_price_view.guest_config_id IN (" & guest_config$ & ") AND sale_curr = '" & cmbCur.Text & "'"
        If Len(cat1$) > 0 Then
            txtSQL$ = txtSQL$ & " AND contract_price_view.room_type_id IN (" & cat1$ & ")"
        End If
        If Len(cat2$) > 0 Then
            txtSQL$ = txtSQL$ & " AND contract_price_view.code1 IN (" & cat2$ & ")"
        End If
        txtSQL$ = txtSQL$ & " ORDER BY contract_price_view.contract_id, contract_price_view.supplier_id, room_type_id, min_config, code1, contract_price_view.start_date, contract_price_view.end_date"
        
    Case 3: 'Guide
        txtSQL$ = "SELECT contract_price_view.*,contract.supplier_code, contract.description + ' - ' + a.description AS item_desc FROM contract_price_view, contract, lookup AS a WHERE contract_price_view.contract_id = contract.contract_id AND contract_price_view.room_type_id = a.id AND a.type = 'GUIDE CATEGORY' AND "
        txtSQL$ = txtSQL$ & "contract_id IN (" & contract$ & ") AND contract_price_view.guest_config_id IN (" & guest_config$ & ") AND sale_curr = '" & cmbCur.Text & "'"
        If Len(cat1$) > 0 Then
            txtSQL$ = txtSQL$ & " AND contract_price_view.room_type_id IN (" & cat1$ & ")"
        End If
        If Len(cat2$) > 0 Then
            txtSQL$ = txtSQL$ & " AND contract_price_view.code1 IN (" & cat2$ & ")"
        End If
        txtSQL$ = txtSQL$ & " ORDER BY contract_price_view.contract_id, contract_price_view.supplier_id, room_type_id, min_config, code1, contract_price_view.start_date, contract_price_view.end_date"
        
    Case 4: 'Coach
        txtSQL$ = "SELECT contract_price_view.*,contract.supplier_code, contract.description + ' - ' + a.description AS item_desc FROM contract_price_view, contract, lookup AS a WHERE contract_price_view.contract_id = contract.contract_id AND contract_price_view.room_type_id = a.id AND a.type = 'BUS CATEGORY' AND "
        txtSQL$ = txtSQL$ & "contract_price_view.contract_id IN (" & contract$ & ") AND contract_price_view.guest_config_id IN (" & guest_config$ & ") AND sale_curr = '" & cmbCur.Text & "'"
        If Len(cat1$) > 0 Then
            txtSQL$ = txtSQL$ & " AND contract_price_view.room_type_id IN (" & cat1$ & ")"
        End If
        If Len(cat2$) > 0 Then
            txtSQL$ = txtSQL$ & " AND contract_price_view.code1 IN (" & cat2$ & ")"
        End If
        txtSQL$ = txtSQL$ & " ORDER BY contract_price_view.contract_id, contract_price_view.supplier_id, room_type_id, min_config, code1, contract_price_view.start_date, contract_price_view.end_date"
        
    Case 5: 'Misc
        txtSQL$ = "SELECT contract_price_view.*,contract.supplier_code, contract.description + ' - ' + a.description + ' - ' + b.description AS item_desc FROM contract_price_view, contract, lookup AS a, lookup AS b WHERE contract_price_view.contract_id = contract.contract_id AND contract_price_view.room_type_id = a.id AND a.type = 'MISC CATEGORY' AND contract_price_view.code1 = b.id AND b.type = 'FIT PRICE CATEGORY' AND "
        txtSQL$ = txtSQL$ & "contract_price_view.contract_id IN (" & contract$ & ") AND contract_price_view.guest_config_id IN (" & guest_config$ & ") AND sale_curr = '" & cmbCur.Text & "'"
        If Len(cat1$) > 0 Then
            txtSQL$ = txtSQL$ & " AND contract_price_view.room_type_id IN (" & cat1$ & ")"
        End If
        If Len(cat2$) > 0 Then
            txtSQL$ = txtSQL$ & " AND contract_price_view.code1 IN (" & cat2$ & ")"
        End If
        txtSQL$ = txtSQL$ & " ORDER BY contract_price_view.contract_id, contract_price_view.supplier_id, room_type_id, min_config, code1, contract_price_view.start_date, contract_price_view.end_date"
        
    Case 10: 'Cruise
        txtSQL$ = "SELECT contract_price_view.*,contract.supplier_code, supplier.name + ' - ' + a.description + ' - ' + b.description AS item_desc FROM contract_price_view, supplier, lookup AS a, lookup AS b WHERE contract_price_view.supplier_id = supplier.supplier_id AND contract_price_view.room_type_id = a.id AND a.type = 'CRUISE CATEGORY' AND contract_price_view.code1 = b.id AND b.type = 'BOARD ARRANGEMENT' AND "
        txtSQL$ = txtSQL$ & "contract_price_view.contract_id IN (" & contract$ & ") AND contract_price_view.guest_config_id IN (" & guest_config$ & ") AND sale_curr = '" & cmbCur.Text & "'"
        If Len(cat1$) > 0 Then
            txtSQL$ = txtSQL$ & " AND contract_price_view.room_type_id IN (" & cat1$ & ")"
        End If
        If Len(cat2$) > 0 Then
            txtSQL$ = txtSQL$ & " AND contract_price_view.code1 IN (" & cat2$ & ")"
        End If
        txtSQL$ = txtSQL$ & " ORDER BY contract_price_view.contract_id, contract_price_view.supplier_id, room_type_id, code1, min_config, contract_price_view.start_date, contract_price_view.end_date"
    
    Case 12: 'Rail
        txtSQL$ = "SELECT contract_price_view.*,contract.supplier_code, supplier.name + ' - ' + a.description + ' - ' + b.description AS item_desc FROM contract_price_view, supplier, lookup AS a, lookup AS b WHERE contract_price_view.supplier_id = supplier.supplier_id AND contract_price_view.room_type_id = a.id AND a.type = 'RAIL CATEGORY' AND contract_price_view.code1 = b.id AND b.type = 'MEAL ARRANGEMENT' AND "
        txtSQL$ = txtSQL$ & "contract_price_view.contract_id IN (" & contract$ & ") AND contract_price_view.guest_config_id IN (" & guest_config$ & ") AND sale_curr = '" & cmbCur.Text & "'"
        If Len(cat1$) > 0 Then
            txtSQL$ = txtSQL$ & " AND contract_price_view.room_type_id IN (" & cat1$ & ")"
        End If
        If Len(cat2$) > 0 Then
            txtSQL$ = txtSQL$ & " AND contract_price_view.code1 IN (" & cat2$ & ")"
        End If
        txtSQL$ = txtSQL$ & " ORDER BY contract_price_view.contract_id, contract_price_view.supplier_id, room_type_id, code1, contract_price_view.start_date, contract_price_view.end_date"
    End Select
    j = 0
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        lastCon = RECSET(0)("contract_id")
        lastSup = RECSET(0)("supplier_id")
        lastGuest = RECSET(0)("guest_config_id")
        lastRoom = RECSET(0)("room_type_id")
        lastCode = RECSET(0)("code1")
        lastMin = RECSET(0)("min_config")
        lastMax = RECSET(0)("max_config")
        If cmbType.ItemData(cmbType.ListIndex) = 1 Or cmbType.ItemData(cmbType.ListIndex) = 10 Or cmbType.ItemData(cmbType.ListIndex) = 12 Then
        item_desc = Trim$(RECSET(0)("item_desc")) & "-" & lastMin & "-" & lastMax & "-" & "Nts"
        Else
        item_desc = Trim$(RECSET(0)("item_desc")) & "-" & lastMin & "-" & lastMax & "-" & "Pax"
        End If
        
        ReDim stDate(0)
        ReDim endDate(0)
        ReDim priceArray(UBound(guest))
                       
        fmtObj.Worksheets(1).Cells(1, 1).Value = item_desc$
        For j = 1 To UBound(guest)
            fmtObj.Worksheets(1).Cells(1, j + 1).Value = guest_desc(j)
        Next j
                
       'i = i + 1
        Do Until RECSET(0).EOF
            If RECSET(0)("price") <> 0 Then
              If lastCon <> RECSET(0)("contract_id") Or lastSup <> RECSET(0)("supplier_id") Or lastRoom <> RECSET(0)("room_type_id") Or lastCode <> RECSET(0)("code1") Or lastMin <> RECSET(0)("min_config") Or lastMax <> RECSET(0)("max_config") Then
              '  ====================================
              i = i + 1
                For j = 1 To UBound(stDate)
                    If j = 1 Then
                        fmtObj.Worksheets(1).Cells(i + 1, 1).Value = Format(stDate(j), "mmm d") & "-" & Format(endDate(j), "mmm d yy")
                    Else
                       fmtObj.Worksheets(1).Cells(i + 1, 1).Value = fmtObj.Worksheets(1).Cells(i + 1, 1).Value & "; " & Format(stDate(j), "mmm d") & "-" & Format(endDate(j), "mmm d")
                    End If
                Next j
                
                For j = 1 To UBound(guest)
                     ' i = i + 1
                    If priceArray(j) <> 0 Then
                        fmtObj.Worksheets(1).Cells(i + 1, j + 1).Value = priceArray(j)
                    End If
                Next j
                
              '================================
                i = i + 2
                If cmbType.ItemData(cmbType.ListIndex) = 1 Or cmbType.ItemData(cmbType.ListIndex) = 10 Or cmbType.ItemData(cmbType.ListIndex) = 12 Then
                fmtObj.Worksheets(1).Cells(i + 1, 1).Value = RECSET(0)("item_desc") & "-" & RECSET(0)("min_config") & "-" & RECSET(0)("max_config") & "-" & "Nts"
                Else
                fmtObj.Worksheets(1).Cells(i + 1, 1).Value = RECSET(0)("item_desc") & "-" & RECSET(0)("min_config") & "-" & RECSET(0)("max_config") & "-" & "Pax"
                End If
                For j = 1 To UBound(guest)
                    fmtObj.Worksheets(1).Cells(i + 1, j + 1).Value = guest_desc(j)
                Next j
                ReDim stDate(0)
                ReDim endDate(0)
                ReDim priceArray(UBound(guest))
            End If
                
                
            End If
            
            For k = 1 To UBound(guest)
                If guest(k) = RECSET(0)("guest_config_id") Then
                    Exit For
                End If
            Next k
            
            If RECSET(0)("price") = priceArray(k) Or priceArray(k) = 0 Then
                If UBound(stDate) > 0 Then
                    dateFound = False
                    For j = 1 To UBound(stDate)
                        If RECSET(0)("start_date") = stDate(j) Or RECSET(0)("end_date") = endDate(j) Then
                            dateFound = True
                            Exit For
                        End If
                    Next j
                    If Not dateFound Then
                        ReDim Preserve stDate(UBound(stDate) + 1)
                        stDate(UBound(stDate)) = RECSET(0)("start_date")
                        ReDim Preserve endDate(UBound(endDate) + 1)
                        endDate(UBound(endDate)) = RECSET(0)("end_date")
                    End If
                    priceArray(k) = RECSET(0)("price")
                Else
                    ReDim Preserve stDate(1)
                    stDate(UBound(stDate)) = RECSET(0)("start_date")
                    ReDim Preserve endDate(1)
                    endDate(UBound(endDate)) = RECSET(0)("end_date")
                     priceArray(k) = RECSET(0)("price")
                End If
            Else
                i = i + 1
                For j = 1 To UBound(stDate)
                    If j = 1 Then
                        fmtObj.Worksheets(1).Cells(i + 1, 1).Value = Format(stDate(j), "mmm d") & "-" & Format(endDate(j), "mmm d yy")
                    Else
                       fmtObj.Worksheets(1).Cells(i + 1, 1).Value = fmtObj.Worksheets(1).Cells(i + 1, 1).Value & "; " & Format(stDate(j), "mmm d") & "-" & Format(endDate(j), "mmm d")
                    End If
                Next j
                
                For j = 1 To UBound(guest)
                     ' i = i + 1
                    If priceArray(j) <> 0 Then
                        fmtObj.Worksheets(1).Cells(i + 1, j + 1).Value = priceArray(j)
                    End If
                Next j
                
                ReDim stDate(1)
                stDate(1) = RECSET(0)("start_date")
                ReDim endDate(1)
                endDate(1) = RECSET(0)("end_date")
                ReDim priceArray(UBound(guest))
                If RECSET(0)("guest_config_id") = 1 Then
                 priceArray(1) = RECSET(0)("price")
                Else
                  priceArray(RECSET(0)("guest_config_id")) = RECSET(0)("price")
                End If
            End If
                    
            lastCon = RECSET(0)("contract_id")
            lastSup = RECSET(0)("supplier_id")
            lastGuest = RECSET(0)("guest_config_id")
            lastRoom = RECSET(0)("room_type_id")
            lastCode = RECSET(0)("code1")
            lastMin = RECSET(0)("min_config")
            lastMax = RECSET(0)("max_config")
            If cmbType.ItemData(cmbType.ListIndex) = 1 Or cmbType.ItemData(cmbType.ListIndex) = 10 Or cmbType.ItemData(cmbType.ListIndex) = 12 Then
            item_desc = Trim$(RECSET(0)("item_desc")) & "-" & lastMin & "-" & lastMax & "-" & "Nts"
            Else
            item_desc = Trim$(RECSET(0)("item_desc")) & "-" & lastMin & "-" & lastMax & "-" & "Pax"
            End If
            RECSET(0).MoveNext
        Loop
        
        i = i + 1
        For j = 1 To UBound(stDate)
            If j = 1 Then
                fmtObj.Worksheets(1).Cells(i + 1, 1).Value = Format(stDate(j), "mmm d") & "-" & Format(endDate(j), "mmm d yy")
             Else
              fmtObj.Worksheets(1).Cells(i + 1, 1).Value = fmtObj.Worksheets(1).Cells(i + 1, 1).Value & "; " & Format(stDate(j), "mmm d") & "-" & Format(endDate(j), "mmm d")
             End If
        Next j
        
        For j = 1 To UBound(guest)
            If priceArray(j) <> 0 Then
                fmtObj.Worksheets(1).Cells(i + 1, j + 1).Value = priceArray(j)
            End If
        Next j
        
        If chkWkend.Value = vbChecked Then  'Print Weekend Rates
            RECSET(0).MoveFirst
          
            i = i + 3
            fmtObj.Worksheets(1).Cells(i, 1).Value = "Weekend Rates"

            lastCon = RECSET(0)("contract_id")
            lastSup = RECSET(0)("supplier_id")
            lastGuest = RECSET(0)("guest_config_id")
            lastRoom = RECSET(0)("room_type_id")
            lastCode = RECSET(0)("code1")
            lastMin = RECSET(0)("min_config")
            lastMax = RECSET(0)("max_config")
            If cmbType.ItemData(cmbType.ListIndex) = 1 Or cmbType.ItemData(cmbType.ListIndex) = 10 Or cmbType.ItemData(cmbType.ListIndex) = 12 Then
            item_desc = Trim$(RECSET(0)("item_desc")) & "-" & lastMin & "-" & lastMax & "-" & "Nts"
            Else
            item_desc = Trim$(RECSET(0)("item_desc")) & "-" & lastMin & "-" & lastMax & "-" & "Pax"
            End If
            ReDim stDate(0)
            ReDim endDate(0)
            ReDim priceArray(UBound(guest))
                           
            i = i + 1
            fmtObj.Worksheets(1).Cells(i, 1).Value = item_desc$
            For j = 1 To UBound(guest)
                fmtObj.Worksheets(1).Cells(i, j + 1).Value = guest_desc(j)
            Next j
           
            'i = i + 1
          '    i = i + 1
        Do Until RECSET(0).EOF
            If RECSET(0)("wkend_price") <> 0 Then
            If lastCon <> RECSET(0)("contract_id") Or lastSup <> RECSET(0)("supplier_id") Or lastRoom <> RECSET(0)("room_type_id") Or lastCode <> RECSET(0)("code1") Or lastMin <> RECSET(0)("min_config") Or lastMax <> RECSET(0)("max_config") Then
                 i = i + 1
              For j = 1 To UBound(stDate)
                    If j = 1 Then
                        fmtObj.Worksheets(1).Cells(i + 1, 1).Value = Format(stDate(j), "mmm d") & "-" & Format(endDate(j), "mmm d yy")
                    Else
                       fmtObj.Worksheets(1).Cells(i + 1, 1).Value = fmtObj.Worksheets(1).Cells(i + 1, 1).Value & "; " & Format(stDate(j), "mmm d") & "-" & Format(endDate(j), "mmm d")
                    End If
                Next j
                
                For j = 1 To UBound(guest)
                     ' i = i + 1
                    If priceArray(j) <> 0 Then
                        fmtObj.Worksheets(1).Cells(i + 1, j + 1).Value = priceArray(j)
                    End If
                Next j
                
              '================================
                i = i + 2
                If cmbType.ItemData(cmbType.ListIndex) = 1 Or cmbType.ItemData(cmbType.ListIndex) = 10 Or cmbType.ItemData(cmbType.ListIndex) = 12 Then
                fmtObj.Worksheets(1).Cells(i + 1, 1).Value = RECSET(0)("item_desc") & "-" & RECSET(0)("min_config") & "-" & RECSET(0)("max_config") & "-" & "Nts"
                Else
                fmtObj.Worksheets(1).Cells(i + 1, 1).Value = RECSET(0)("item_desc") & "-" & RECSET(0)("min_config") & "-" & RECSET(0)("max_config") & "-" & "Pax"
                End If
              
                For j = 1 To UBound(guest)
                    fmtObj.Worksheets(1).Cells(i + 1, j + 1).Value = guest_desc(j)
                Next j
                ReDim stDate(0)
                ReDim endDate(0)
                ReDim priceArray(UBound(guest))
            End If
                
                
            End If
               
                For k = 1 To UBound(guest)
                    If guest(k) = RECSET(0)("guest_config_id") Then
                        Exit For
                    End If
                Next k
                
                If RECSET(0)("wkend_price") <> 0 Then
                    If RECSET(0)("wkend_price") = priceArray(k) Or priceArray(k) = 0 Then
                        If UBound(stDate) > 0 Then
                            dateFound = False
                            For j = 1 To UBound(stDate)
                                If RECSET(0)("start_date") = stDate(j) Or RECSET(0)("end_date") = endDate(j) Then
                                    dateFound = True
                                    Exit For
                                End If
                            Next j
                            If Not dateFound Then
                                ReDim Preserve stDate(UBound(stDate) + 1)
                                stDate(UBound(stDate)) = RECSET(0)("start_date")
                                ReDim Preserve endDate(UBound(endDate) + 1)
                                endDate(UBound(endDate)) = RECSET(0)("end_date")
                            End If
                            priceArray(k) = RECSET(0)("wkend_price")
                        Else
                            ReDim Preserve stDate(1)
                            stDate(UBound(stDate)) = RECSET(0)("start_date")
                            ReDim Preserve endDate(1)
                            endDate(UBound(endDate)) = RECSET(0)("end_date")
                            priceArray(k) = RECSET(0)("wkend_price")
                        End If
                    Else
                        i = i + 1
                        For j = 1 To UBound(stDate)
                            If j = 1 Then
                                fmtObj.Worksheets(1).Cells(i + 1, 1).Value = Format(stDate(j), "mmm d") & "-" & Format(endDate(j), "mmm d yy")
                            Else
                                fmtObj.Worksheets(1).Cells(i + 1, 1).Value = fmtObj.Worksheets(1).Cells(i + 1, 1).Value & "; " & Format(stDate(j), "mmm d") & "-" & Format(endDate(j), "mmm d")
                            End If
                        Next j
                        
                        For j = 1 To UBound(guest)
                            If priceArray(j) <> 0 Then
                                fmtObj.Worksheets(1).Cells(i + 1, j + 1).Value = priceArray(j)
                            End If
                        Next j
                        
                        ReDim stDate(1)
                        stDate(1) = RECSET(0)("start_date")
                        ReDim endDate(1)
                        endDate(1) = RECSET(0)("end_date")
                      '' ReDim priceArray(UBound(guest))
                       '' priceArray(1) = RECSET(0)("wkend_price")
                       ReDim priceArray(UBound(guest))
                        If RECSET(0)("guest_config_id") = 1 Then
                         priceArray(1) = RECSET(0)("wkend_price")
                        Else
                          priceArray(RECSET(0)("guest_config_id")) = RECSET(0)("wkend_price")
                        End If
                    End If
                End If
                
                lastCon = RECSET(0)("contract_id")
                lastSup = RECSET(0)("supplier_id")
                lastGuest = RECSET(0)("guest_config_id")
                lastRoom = RECSET(0)("room_type_id")
                lastCode = RECSET(0)("code1")
                lastMin = RECSET(0)("min_config")
                lastMax = RECSET(0)("max_config")
                If cmbType.ItemData(cmbType.ListIndex) = 1 Or cmbType.ItemData(cmbType.ListIndex) = 10 Or cmbType.ItemData(cmbType.ListIndex) = 12 Then
                item_desc = Trim$(RECSET(0)("item_desc")) & "-" & lastMin & "-" & lastMax & "-" & "Nts"
                Else
                item_desc = Trim$(RECSET(0)("item_desc")) & "-" & lastMin & "-" & lastMax & "-" & "Pax"
                End If
                RECSET(0).MoveNext
            Loop
            i = i + 1
            For j = 1 To UBound(stDate)
                If j = 1 Then
                    fmtObj.Worksheets(1).Cells(i + 1, 1).Value = Format(stDate(j), "mmm d") & "-" & Format(endDate(j), "mmm d yy")
                Else
                    fmtObj.Worksheets(1).Cells(i + 1, 1).Value = fmtObj.Worksheets(1).Cells(i + 1, 1).Value & "; " & Format(stDate(j), "mmm d") & "-" & Format(endDate(j), "mmm d")
                End If
            Next j
            
            For j = 1 To UBound(guest)
                If priceArray(j) <> 0 Then
                    fmtObj.Worksheets(1).Cells(i + 1, j + 1).Value = priceArray(j)
                End If
            Next j
         'End If
        End If
    End If
    
    fmtObj.Workbooks(1).SaveAs txtItem(0).Text
    fmtObj.Visible = True
    
    Set fmtObj = Nothing
    
End Sub

Private Sub SetStep()
Dim i As Integer

    frmConExprt.Caption = txtStep(step_no)
    Fra(step_no).enabled = True
    Fra(step_no).ZOrder (0)
        
    'Disable other frames
    For i = 0 To step_no - 1
        If i <> step_no Then
            Fra(i).enabled = False
        End If
    Next i
    
    If step_no = 0 Then
        cmdNav(2).enabled = False
    Else
        cmdNav(2).enabled = True
    End If
    
    If step_no = totSteps - 1 Then
        cmdNav(3).enabled = False
    Else
        cmdNav(3).enabled = True
    End If
        
End Sub

Private Sub loadConDetail()
Dim txtSQL$, txtCon$
Dim i As Integer

    txtCon$ = ""
    For i = 1 To grdCon.Rows - 1
        If Val(grdCon.TextMatrix(i, 1)) > 0 Then
            If Len(txtCon$) = 0 Then
                txtCon$ = grdCon.TextMatrix(i, 1)
            Else
                txtCon$ = txtCon$ & ", " & grdCon.TextMatrix(i, 1)
            End If
        End If
    Next i
    
    txtSQL$ = "SELECT MAX(start_date), MAX(end_date) FROM contract WHERE contract_id IN (" & txtCon & ")"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        If IsDate(RECSET(0).fields(0).Value) Then
            dtPick(0).Value = RECSET(0).fields(0).Value
        End If
        If IsDate(RECSET(0).fields(1).Value) Then
            dtPick(1).Value = RECSET(0).fields(1).Value
        End If
    End If
    
    txtSQL$ = "SELECT DISTINCT 0, sale_curr FROM contract_price WHERE contract_id IN (" & txtCon & ") ORDER BY sale_curr"
    Call LoadBox(cmbCur, txtSQL$, 0)
    If cmbCur.ListCount > 0 Then
        Call ChooseText(cmbCur, gCurr)
    End If
    
End Sub

Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)

    If Index = 1 And KeyAscii = 13 Then
        Call loadContracts
    End If
    
End Sub

