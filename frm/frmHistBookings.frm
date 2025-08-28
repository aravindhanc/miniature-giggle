VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmHistBookings 
   Caption         =   "Historial Bookings"
   ClientHeight    =   4800
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   9540
   LinkTopic       =   "Form1"
   ScaleHeight     =   4800
   ScaleWidth      =   9540
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkBox1Array 
      BackColor       =   &H00FFFFFF&
      Height          =   225
      Index           =   0
      Left            =   8880
      TabIndex        =   7
      Top             =   960
      Width           =   195
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      Height          =   315
      Left            =   8280
      TabIndex        =   3
      Top             =   240
      Width           =   1095
   End
   Begin VB.PictureBox pBox1 
      Height          =   855
      Left            =   0
      ScaleHeight     =   795
      ScaleWidth      =   9495
      TabIndex        =   5
      Top             =   0
      Width           =   9550
      Begin VB.CommandButton cmdSave 
         Caption         =   "Save"
         Enabled         =   0   'False
         Height          =   315
         Left            =   4080
         TabIndex        =   2
         Top             =   240
         Width           =   1095
      End
      Begin VB.CommandButton cmdLoad 
         Caption         =   "Load"
         Enabled         =   0   'False
         Height          =   315
         Left            =   2880
         TabIndex        =   1
         Top             =   240
         Width           =   1095
      End
      Begin VB.TextBox txtTripId 
         Height          =   285
         Left            =   960
         TabIndex        =   0
         Top             =   240
         Width           =   1815
      End
      Begin VB.Label lblTripId 
         Caption         =   "Res#:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   360
         TabIndex        =   6
         Top             =   255
         Width           =   975
      End
   End
   Begin MSDataGridLib.DataGrid DBGrid1 
      Height          =   3950
      Left            =   0
      TabIndex        =   4
      Top             =   850
      Width           =   9540
      _ExtentX        =   16828
      _ExtentY        =   6959
      _Version        =   393216
      HeadLines       =   1
      RowHeight       =   15
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   ""
         Caption         =   ""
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
      BeginProperty Column01 
         DataField       =   ""
         Caption         =   ""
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
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmHistBookings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' dc-mod #1689 2013-10-31 Update pax details in Salesforce for historical bookings

Option Explicit

Dim WithEvents datAR        As ADODB.Recordset
Attribute datAR.VB_VarHelpID = -1
Dim WithEvents datVL        As ADODB.Recordset
Attribute datVL.VB_VarHelpID = -1

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdLoad_Click()
    ShowPaxList
End Sub

Private Sub cmdSave_Click()
    Dim txtSQL$
    Dim i
    
    datAR.MoveFirst
    txtSQL$ = ""
    Do While Not datAR.EOF
        ' create update and insert statement
        If chkBox1Array(i).Value = 1 Then
            If Len(datAR.fields(4)) > 0 Then
                If txtSQL$ <> "" Then
                   txtSQL$ = txtSQL & "; "
                End If
                txtSQL$ = txtSQL & "UPDATE historical_bookings SET status = 1, modified_by = 'SYSTEM', modified_datetime = getdate() WHERE trip_id = '" & txtTripId.Text & "' AND pax_id = " & datAR.fields(1) & " AND status = 0; "
                ' APP-3331
                txtSQL$ = txtSQL & "INSERT INTO historical_bookings (trip_id, pax_id, created_by, created_datetime, modified_by, modified_datetime, status) "
                txtSQL$ = txtSQL & "VALUES('" & txtTripId.Text & "', '" & datAR.fields(1) & "', '" & FixQuote(gUSRID) & "', getdate(), '" & gUSRID & "', getdate(), 0)"
            Else
                MsgBox "Warning! Invalid Club# for Pax#" & datAR.fields(1) & ", Min. (4) digit and numeric only."
                txtSQL$ = ""
                Exit Do
            End If
        End If
        ' Move to the next record.
        i = i + 1
        datAR.MoveNext
    Loop

    If txtSQL$ <> "" Then
        gDB.BeginTrans
        ' add additional record to sfqueue
        txtSQL$ = txtSQL & "; INSERT INTO SFQUEUE (entityType, entityId, queued, dequeueCount) "
        txtSQL$ = txtSQL & "VALUES ('Historical', " & txtTripId.Text & ", getdate(), 0)"
        ' end
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            gDB.RollbackTrans
            Exit Sub
        End If
        gDB.CommitTrans
        datAR.UpdateBatch (adAffectAll)
        Call MsgBox("Your data has been successfully updated.", vbExclamation, GetAppTitle)
    End If
    
End Sub

Private Sub DBGrid1_AfterColEdit(ByVal ColIndex As Integer)
    If ColIndex = 3 And (Len(DBGrid1.Columns(ColIndex).Text) > 0) Then
        DBGrid1.Columns(ColIndex).Value = StrConv(DBGrid1.Columns(ColIndex).Value, vbProperCase)
    End If
End Sub

Private Sub DBGrid1_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
    If ColIndex = 3 Then
        If (Len(DBGrid1.Columns(ColIndex).Text) <= 0) Then
            Cancel = True
            MsgBox "Warning! Invalid First Name, require field."
        ElseIf Len(DBGrid1.Columns(ColIndex).Text) > 30 Then
            Cancel = True
            MsgBox "Warning! Invalid First Name, Only accept up to 30 char(s)."
        End If
    ElseIf ColIndex = 4 Then
        If (Len(DBGrid1.Columns(ColIndex).Text) > 0) Then
            If Not ValidateClubNo(DBGrid1.Columns(ColIndex).Text) Then
                Cancel = True
                MsgBox "Warning! Invalid Club#, Min. (4) digit and numeric only."
                chkBox1Array(DBGrid1.row).Value = 0
            Else
                Dim t
                t = "select trip_id " & _
                "from pax_list " & _
                "where trip_id = '" & txtTripId.Text & "' AND " & _
                "discoverersclubno = '" & DBGrid1.Columns(ColIndex).Text & "'"
                
                Set datVL = New ADODB.Recordset
                datVL.Open t, gDB, adOpenStatic, adLockBatchOptimistic
                If datVL.EOF Then
                    chkBox1Array(DBGrid1.row).Value = 1
                Else
                    Cancel = True
                    MsgBox "Warning! Invalid Club# for Pax#" & DBGrid1.Columns(1).Text & ", Number already exists."
                End If
            End If
        Else
            chkBox1Array(DBGrid1.row).Value = 0
        End If
    End If
End Sub

Private Sub DBGrid1_ColResize(ByVal ColIndex As Integer, Cancel As Integer)
    Dim i   As Long
    i = Me.DBGrid1.Columns(ColIndex).width
End Sub

Private Sub txtTripId_Change()
    With Me.txtTripId
        If Not IsNumeric(.Text) And .Text <> vbNullString Then
            MsgBox "Warning! Invalid Trip Id, numeric only."
            .Text = vbNullString
        End If
    End With
    cmdLoad.enabled = Len(Me.txtTripId.Text) > 0
End Sub

Private Sub txtTripId_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        ShowPaxList
    End If
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    Me.DBGrid1.height = Me.height - (Me.pBox1.height + 450)
End Sub

Private Sub ShowPaxList()
    Dim t           As String
    Dim osp         As VB6MousePointer
    
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    
    On Error GoTo GB_ERR
        
    t = "select trip_id, " & _
        "pax_id [Pax#], " & _
        "last_name [Last Name], " & _
        "first_name [First Name], " & _
        "discoverersclubno [Club#], " & _
        "'' [Upload]" & _
        "from pax_list " & _
        "where trip_id = '" & txtTripId.Text & "'"
    
    Set datAR = New ADODB.Recordset
    datAR.Open t, gDB, adOpenStatic, adLockBatchOptimistic
    Set Me.DBGrid1.DataSource = datAR
    SetColWidths
        
    cmdSave.enabled = datAR.RecordCount > 0
GB_END:
    SetMousePointer osp
    Exit Sub
GB_ERR:
    Ehandler Err.Number, Err.Description
    GoTo GB_END
End Sub

Private Sub SetColWidths()
    With Me.DBGrid1
            .Columns(0).Visible = False
            .Columns(1).width = 500
            .Columns(1).Locked = True
            .Columns(2).width = 2250
            .Columns(2).Locked = True
            .Columns(3).width = 2250
            .Columns(4).width = 1500
            .Columns(5).Locked = True
    End With
    SetCheckboxes 5, chkBox1Array
    Me.Refresh
End Sub

Public Function ValidateClubNo(clubNo As String) As Boolean
    Dim objRE
    Set objRE = New RegExp
    
    With objRE
        .Pattern = "^[1-9]\d{3,9}$"
        .IgnoreCase = True
        .Global = True
    End With
    
    ValidateClubNo = objRE.Test(clubNo)
End Function

Private Sub SetCheckboxes(ColNdx As Long, ByRef ChkboxArray As Object)
    'bInSetCheckboxes = True
On Error GoTo ErrorExit
    Dim i
    Dim obj As Object
    Set obj = DBGrid1
        
    Dim OffsetX As Long, OffsetY As Long
    If Not ChkboxArray(0).Container Is DBGrid1.Container Then
        CalcContainerOffset obj, OffsetX, OffsetY
    End If
    
    On Error Resume Next
    
    With DBGrid1
        If (ChkboxArray.UBound <> .VisibleRows) Then
            For i = ChkboxArray.UBound + 1 To .VisibleRows - 1
                load ChkboxArray(i)
                ChkboxArray(i).width = 190
                ChkboxArray(i).height = 190
            Next
            For i = .VisibleRows To ChkboxArray.UBound
                Unload ChkboxArray(i)
            Next
        End If
    
        OffsetX = OffsetX + (.Columns(ColNdx).width - ChkboxArray(0).width) / 2
        OffsetY = OffsetY + 25 ''(.RowHeight - ChkboxArray(0).Height) / 2

        .Columns(ColNdx).Alignment = dbgCenter
        .Columns(ColNdx).Locked = True
        
        If .LeftCol <= ColNdx Then
            For i = 0 To .VisibleRows - 1
                ChkboxArray(i).Value = Abs(.Columns(ColNdx).CellValue(.RowBookmark(i)))
                ChkboxArray(i).Top = .Top + .RowTop(i) + OffsetY
                ChkboxArray(i).Left = .Left + .Columns(ColNdx).Left + OffsetX
                ChkboxArray(i).Visible = True
                ChkboxArray(i).ZOrder
            Next
        Else
            i = 0
        End If
        
        For i = i To ChkboxArray.UBound
            ChkboxArray(i).Visible = False
        Next
        
    End With
   
ExitPoint:
    'bInSetCheckboxes = False
    Exit Sub

ErrorExit:
    Resume ExitPoint
End Sub

Public Function CalcContainerOffset( _
        obj As Object, _
        ByRef OffsetX As Long, _
        ByRef OffsetY As Long _
    )
    
    Do While Not (obj.Container Is obj.Parent)
        Set obj = obj.Container
        If Not (obj Is Nothing) Then
            OffsetX = OffsetX + obj.Left
            OffsetY = OffsetY + obj.Top
            
            '' The offsets for borders below are not exact for frames,
            '' this positioning algorithm works perfectly at any depth
            '' of nested pictureboxes, with any combination of borders
            '' and/or 3D at any levels.
            ''
            '' Using a frame with borders and/or 3d throws a visible skew
            '' on the positions but this should be fixable with some trial
            '' and error -- the skew is no more than 2 px. per frame.
            ''
            '' Other containers may be subject to different metrics.
            ''
            If obj.BorderStyle = 1 Then '' fixed single
                If obj.Appearance = 1 Then '' 3d
                    OffsetX = OffsetX + 30
                    OffsetY = OffsetY + 30
                Else
                    OffsetX = OffsetX + 15
                    OffsetY = OffsetY + 15
                End If
            End If
        End If
        If (TypeOf obj Is Form) Or (TypeOf obj Is MDIForm) Then Exit Do
    Loop

End Function

