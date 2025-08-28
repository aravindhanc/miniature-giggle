VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmQue 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Schedule Changes - Air"
   ClientHeight    =   6195
   ClientLeft      =   150
   ClientTop       =   720
   ClientWidth     =   8625
   Icon            =   "frmQue.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6195
   ScaleWidth      =   8625
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   8
      Left            =   3840
      TabIndex        =   7
      Top             =   120
      Width           =   495
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   6
      Left            =   5280
      TabIndex        =   17
      Top             =   840
      Width           =   1215
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   7
      Left            =   5280
      TabIndex        =   13
      Top             =   120
      Width           =   1215
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   5
      Left            =   5280
      TabIndex        =   15
      Top             =   480
      Width           =   1215
   End
   Begin VB.CheckBox Check1 
      Alignment       =   1  'Right Justify
      Caption         =   "Connection Check:"
      Height          =   255
      Left            =   6600
      TabIndex        =   18
      Top             =   120
      Value           =   1  'Checked
      Width           =   1695
   End
   Begin VB.CommandButton cmd 
      Caption         =   "Process Que"
      Height          =   285
      Index           =   0
      Left            =   6960
      TabIndex        =   19
      Top             =   480
      Width           =   1335
   End
   Begin VB.CommandButton cmd 
      Caption         =   "Clear"
      Height          =   285
      Index           =   1
      Left            =   6960
      TabIndex        =   20
      Top             =   840
      Width           =   1335
   End
   Begin MSFlexGridLib.MSFlexGrid grdflights 
      Height          =   1815
      Index           =   0
      Left            =   120
      TabIndex        =   22
      Top             =   1560
      Width           =   8295
      _ExtentX        =   14631
      _ExtentY        =   3201
      _Version        =   393216
      Cols            =   15
      WordWrap        =   -1  'True
      AllowUserResizing=   3
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   4
      Left            =   3240
      TabIndex        =   11
      Text            =   "RESNO"
      Top             =   840
      Width           =   1095
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   3
      Left            =   3240
      TabIndex        =   9
      Text            =   "R"
      Top             =   480
      Width           =   1095
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   0
      ScaleHeight     =   495
      ScaleWidth      =   8625
      TabIndex        =   25
      Top             =   5700
      Width           =   8625
      Begin VB.CommandButton cmd 
         Caption         =   "Cancel"
         Height          =   375
         Index           =   3
         Left            =   7200
         TabIndex        =   24
         Top             =   0
         Width           =   975
      End
      Begin VB.CommandButton cmd 
         Caption         =   "Save"
         Height          =   375
         Index           =   2
         Left            =   5760
         TabIndex        =   23
         Top             =   0
         Width           =   975
      End
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   2
      Left            =   1320
      TabIndex        =   5
      Top             =   840
      Width           =   495
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   1
      Left            =   1320
      TabIndex        =   3
      Top             =   480
      Width           =   495
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   0
      Left            =   1320
      TabIndex        =   1
      Top             =   120
      Width           =   495
   End
   Begin MSFlexGridLib.MSFlexGrid grdflights 
      Height          =   1815
      Index           =   1
      Left            =   120
      TabIndex        =   26
      Top             =   3720
      Width           =   8295
      _ExtentX        =   14631
      _ExtentY        =   3201
      _Version        =   393216
      Cols            =   15
      WordWrap        =   -1  'True
      AllowUserResizing=   3
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Major Schd. Change Que:"
      Height          =   255
      Index           =   10
      Left            =   1800
      TabIndex        =   6
      Top             =   120
      Width           =   1935
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Time Diff:"
      Height          =   255
      Index           =   9
      Left            =   4440
      TabIndex        =   16
      Top             =   840
      Width           =   735
   End
   Begin VB.Label lbl 
      Caption         =   "Major Schedule Changes:"
      Height          =   255
      Index           =   8
      Left            =   120
      TabIndex        =   27
      Top             =   3480
      Width           =   2055
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Server:"
      Height          =   255
      Index           =   7
      Left            =   4680
      TabIndex        =   12
      Top             =   120
      Width           =   495
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Port:"
      Height          =   255
      Index           =   5
      Left            =   4800
      TabIndex        =   14
      Top             =   480
      Width           =   375
   End
   Begin VB.Label lbl 
      Caption         =   "Minor Schedule Changes:"
      Height          =   255
      Index           =   6
      Left            =   120
      TabIndex        =   21
      Top             =   1320
      Width           =   2175
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Reference Key:"
      Height          =   255
      Index           =   4
      Left            =   1920
      TabIndex        =   10
      Top             =   840
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Reference In:"
      Height          =   255
      Index           =   3
      Left            =   2040
      TabIndex        =   8
      Top             =   480
      Width           =   1095
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Failure Que:"
      Height          =   255
      Index           =   2
      Left            =   240
      TabIndex        =   4
      Top             =   840
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Success Que:"
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   2
      Top             =   480
      Width           =   1095
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Que Number:"
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   975
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Process Que"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Save"
         Index           =   2
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   4
      End
   End
End
Attribute VB_Name = "frmQue"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

    '*****************************************************************************************************************************************
    '********************************  Air Server Sabre Command for Processing  **************************************************************
    '*****************************************************************************************************************************************
    ' Where records = TK,KK,KL,SC Sabre command is .1HK where 1 is the line number in Sabre.
    ' Where records = UN,WL Sabre command is .1XK where 1 is the line number in Sabre.
    ' Where records = WK Sabre command is X1 where 1 is the line number in Sabre.
    ' Where records = UU,NO AirServer Push to bad que.
    ' AirServer Also exe the VCT* to verify the times on the ITIN.
    '*****************************************************************************************************************************************

Dim clp$

Private Sub cmd_Click(Index As Integer)
Dim i As Integer

    Select Case Index
    Case 0:     'Process Que
        Call flemnu_Click(0)
        
    Case 1:     'Clear
        For i = 0 To 4
            txt(i).Text = ""
        Next i
        Call CLEARGrid(grdflights(0), clp)
        Call CLEARGrid(grdflights(1), clp)
        
    Case 2:     'Save
        Call flemnu_Click(2)
        
    Case 3:     'Cancel
        Unload Me
            
    End Select
    
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim i As Integer
Dim j As Integer
Dim k As Integer
Dim l As Integer
Dim m As Integer
Dim departure_id As Integer
Dim arrival_id As Integer
Dim order_id As Integer
Dim supplier_id As Integer
Dim myObj As New AClient.AClientc
Dim txtSQL$, tmptime$, sendString$, Tmp$, stime$, dtime$, atime$, arrivedate$, lstPNR$, timed$
Dim lstref As Long
Dim note_id As Long
Dim validPNR As Boolean
Dim errlog$

    Select Case Index:
    Case 0:     'Process Que
        For i = 0 To 4
            Select Case i
            Case 0, 1, 2:
                If Not IsNumeric(txt(i).Text) Then
                    Call MsgBox(Left$(Trim$(lbl(i).Caption), Len(Trim$(lbl(i).Caption)) - 1) & " Must Be Numeric.", vbExclamation, GetAppTitle)
                    txt(i).SetFocus
                    Exit Sub
                End If
            Case 3, 4:
                If Len(Trim$(txt(i).Text)) <= 0 Then
                    Call MsgBox(Left$(Trim$(lbl(i).Caption), Len(Trim$(lbl(i).Caption)) - 1) & " Must Have a Value.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
            End Select
        Next i
        If Check1.Value = vbChecked Then
            Check1.Tag = "Y"
        Else
            Check1.Tag = "N"
        End If
        
        Call CLEARGrid(grdflights(0), clp)
        Call CLEARGrid(grdflights(1), clp)
        
        myObj.address = txt(7).Text
        myObj.Port = txt(5).Text
        myObj.TimeOut = 60
        
'        myObj.QueNumber = Trim$(txt(0).Text)
'        myObj.SuccessQue = Trim$(txt(1).Text)
'        myObj.FailureQue = Trim$(txt(2).Text)
'        myObj.ReferenceIn = Trim$(txt(3).Text)
'        myObj.ReferenceKey = Trim$(txt(4).Text)
'        myObj.MyName = gUSRID

        sendString$ = "AS_TransType=SCHG^AS_ParseMode=7^AS_Que=" & Trim$(txt(0).Text) & "^AS_ReferenceIn=" & Trim$(txt(3).Text) & "^AS_ReferenceKey=" & Trim$(txt(4).Text) & "^AS_RcvdBy=AIRSERVER^AS_ConnectionCheck=" & Check1.Tag & "^AS_SuccessQue=" & Trim$(txt(1).Text) & " ^AS_FailureQue=" & Trim$(txt(2).Text) & "^"
        myObj.QUERY = sendString$
        
        j = 0
        If myObj.ConnectToServer Then
            DoEvents
'            If myObj.ProcessSchedChanges = True Then
            If myObj.RunQuery = True Then
                Do Until myObj.response = "Done"
                    'TK,KK,KL,SL get changed to HK
                    'WK,WL get changed to X
                    'UN, VU, NO get changed to nothing or nothing changes
                Loop

                'j = myObj.LegCount
                If myObj.legCount > 0 Then
                    For i = 1 To myObj.legCount
'                        If InStr(myObj.FlightDepTime(i), ":") <= 0 Then
'                            tmptime = Left$(Trim$(myObj.FlightDepTime(i)), Len(Trim$(myObj.FlightDepTime(i))) - 1)
'                            Tmp = Right$(Trim$(myObj.FlightDepTime(i)), 1)
'                            If Tmp = "N" Then
'                                Tmp = "P"
'                            End If
'                            If Len(Trim$(tmptime)) = 3 Then
'                                tmptime = Left$(tmptime, 1) & ":" & Right$(tmptime, 2) & " " & Tmp
'                                dtime = FormatDateTime(tmptime, vbShortTime)
'                            ElseIf Len(Trim$(tmptime)) = 4 Then
'                                tmptime = Left$(tmptime, 2) & ":" & Right$(tmptime, 2) & " " & Tmp
'                                dtime = FormatDateTime(tmptime, vbShortTime)
'                            End If
'                        Else
'                            dtime = myObj.FlightDepTime(i)
'                        End If
'                        'Calculate arrival Time
'                        If InStr(myObj.FlightArrTime(i), ":") <= 0 Then
'                            If InStr(1, myObj.FlightArrTime(i), "+") > 0 Then
'                                tmptime = Left$(Trim$(myObj.FlightArrTime(i)), Len(Trim$(myObj.FlightArrTime(i))) - 3)
'                                Tmp = Right$(Trim$(myObj.FlightArrTime(i)), 3)
'                                Tmp = Left$(Tmp, 1)
'                            Else
'                                tmptime = Left$(Trim$(myObj.FlightArrTime(i)), Len(Trim$(myObj.FlightArrTime(i))) - 1)
'                                Tmp = Right$(Trim$(myObj.FlightArrTime(i)), 1)
'                            End If
'
'                            If Tmp = "N" Then
'                                Tmp = "P"
'                            End If
'
'                            If Len(Trim$(tmptime)) = 3 Then
'                                tmptime = Left$(tmptime, 1) & ":" & Right$(tmptime, 2) & " " & Tmp
'                                atime = FormatDateTime(tmptime, vbShortTime)
'                            ElseIf Len(Trim$(tmptime)) = 4 Then
'                                tmptime = Left$(tmptime, 2) & ":" & Right$(tmptime, 2) & " " & Tmp
'                                atime = FormatDateTime(tmptime, vbShortTime)
'                            End If
'                        Else
'                            atime = myObj.FlightArrTime(i)
'                        End If
'
'                        'Calculate arrival date
'                        If InStr(1, myObj.FlightArrTime(i), "+", 1) > 0 Then
'                            arrivedate = DateAdd("d", 1, myObj.FlightDate(i))
'                        Else
'                            arrivedate = myObj.FlightDate(i)
'                        End If
                        
                        j = i
                        lstPNR$ = Trim$(mId(myObj.Reference(j), 12))
                        validPNR = True
                        Do While lstPNR$ = Trim$(mId(myObj.Reference(j), 12))
                            If j > myObj.legCount Then Exit Do
                            lstPNR$ = Trim$(mId(myObj.Reference(j), 12))
                            If validPNR = True Then
                                If InStr(myObj.FlightDepTime(j), ":") <= 0 Then
                                    tmptime = Left$(Trim$(myObj.FlightDepTime(j)), Len(Trim$(myObj.FlightDepTime(j))) - 1)
                                    Tmp = Right$(Trim$(myObj.FlightDepTime(j)), 1)
                                    If Tmp = "N" Then
                                        Tmp = "P"
                                    End If
                                    If Len(Trim$(tmptime)) = 3 Then
                                        tmptime = Left$(tmptime, 1) & ":" & Right$(tmptime, 2) & " " & Tmp
                                        dtime = FormatDateTime(tmptime, vbShortTime)
                                    ElseIf Len(Trim$(tmptime)) = 4 Then
                                        tmptime = Left$(tmptime, 2) & ":" & Right$(tmptime, 2) & " " & Tmp
                                        dtime = FormatDateTime(tmptime, vbShortTime)
                                    End If
                                Else
                                    dtime = myObj.FlightDepTime(j)
                                End If
                                'Calculate arrival Time
                                If InStr(myObj.FlightArrTime(j), ":") <= 0 Then
                                    If InStr(1, myObj.FlightArrTime(j), "+") > 0 Then
                                        tmptime = Left$(Trim$(myObj.FlightArrTime(j)), Len(Trim$(myObj.FlightArrTime(j))) - 3)
                                        Tmp = Right$(Trim$(myObj.FlightArrTime(j)), 3)
                                        Tmp = Left$(Tmp, 1)
                                    Else
                                        tmptime = Left$(Trim$(myObj.FlightArrTime(j)), Len(Trim$(myObj.FlightArrTime(j))) - 1)
                                        Tmp = Right$(Trim$(myObj.FlightArrTime(j)), 1)
                                    End If
                                
                                    If Tmp = "N" Then
                                        Tmp = "P"
                                    End If
                                
                                    If Len(Trim$(tmptime)) = 3 Then
                                        tmptime = Left$(tmptime, 1) & ":" & Right$(tmptime, 2) & " " & Tmp
                                        atime = FormatDateTime(tmptime, vbShortTime)
                                    ElseIf Len(Trim$(tmptime)) = 4 Then
                                        tmptime = Left$(tmptime, 2) & ":" & Right$(tmptime, 2) & " " & Tmp
                                        atime = FormatDateTime(tmptime, vbShortTime)
                                    End If
                                Else
                                    atime = myObj.FlightArrTime(j)
                                End If
                                
                                'Calculate arrival date
                                If InStr(1, myObj.FlightArrTime(j), "+", 1) > 0 Then
                                    arrivedate = DateAdd("d", 1, myObj.FlightDate(j))
                                ElseIf atime < dtime Then
                                    arrivedate = DateAdd("d", 1, myObj.FlightDate(j))
                                Else
                                    arrivedate = myObj.FlightDate(j)
                                End If
                                
                                txtSQL = "SELECT departure_date, departure_time, arrival_date, arrival_time FROM trip_air_view WHERE trip_id = " & mId(myObj.Reference(j), 1, 5) & " AND pnr = '" & mId(myObj.Reference(j), 12) & "' AND airline_code = '" & myObj.FlightCarrier(j) & "' AND orig = '" & myObj.FlightDepCity(j) & "' AND dest = '" & myObj.FlightArrCity(j) & "'"
                                If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
                                    'check for date & time difference
                                    If Abs(DateDiff("n", FormatDateTime(RECSET(0)("departure_time"), vbShortTime), FormatDateTime(dtime, vbShortTime))) > Val(txt(6).Text) _
                                        Or Abs(DateDiff("n", FormatDateTime(RECSET(0)("arrival_time"), vbShortTime), FormatDateTime(atime, vbShortTime))) > Val(txt(6).Text) _
                                        Or Format(RECSET(0)("departure_date"), gDateFmt) <> Format(myObj.FlightDate(j), gDateFmt) _
                                        Or Format(RECSET(0)("arrival_date"), gDateFmt) <> Format(arrivedate, gDateFmt) Then
                                            validPNR = False
                                    End If
                                Else
                                    validPNR = False
                                End If
                            End If
                            j = j + 1
                        Loop
                        
                        j = j - 1
                        l = 0
                        m = 0
                        If grdflights(0).Rows > 2 Then
                            l = grdflights(0).Rows - 1
                        End If
                        If grdflights(1).Rows > 2 Then
                            m = grdflights(1).Rows - 1
                        End If
                        
                        For k = i To j
                            If InStr(myObj.FlightDepTime(k), ":") <= 0 Then
                                tmptime = Left$(Trim$(myObj.FlightDepTime(k)), Len(Trim$(myObj.FlightDepTime(k))) - 1)
                                Tmp = Right$(Trim$(myObj.FlightDepTime(k)), 1)
                                If Tmp = "N" Then
                                    Tmp = "P"
                                End If
                                If Len(Trim$(tmptime)) = 3 Then
                                    tmptime = Left$(tmptime, 1) & ":" & Right$(tmptime, 2) & " " & Tmp
                                    dtime = FormatDateTime(tmptime, vbShortTime)
                                ElseIf Len(Trim$(tmptime)) = 4 Then
                                    tmptime = Left$(tmptime, 2) & ":" & Right$(tmptime, 2) & " " & Tmp
                                    dtime = FormatDateTime(tmptime, vbShortTime)
                                End If
                            Else
                                dtime = myObj.FlightDepTime(k)
                            End If
                            'Calculate arrival Time
                            If InStr(myObj.FlightArrTime(k), ":") <= 0 Then
                                If InStr(1, myObj.FlightArrTime(k), "+") > 0 Then
                                    tmptime = Left$(Trim$(myObj.FlightArrTime(k)), Len(Trim$(myObj.FlightArrTime(k))) - 3)
                                    Tmp = Right$(Trim$(myObj.FlightArrTime(k)), 3)
                                    Tmp = Left$(Tmp, 1)
                                Else
                                    tmptime = Left$(Trim$(myObj.FlightArrTime(k)), Len(Trim$(myObj.FlightArrTime(k))) - 1)
                                    Tmp = Right$(Trim$(myObj.FlightArrTime(k)), 1)
                                End If
                            
                                If Tmp = "N" Then
                                    Tmp = "P"
                                End If
                            
                                If Len(Trim$(tmptime)) = 3 Then
                                    tmptime = Left$(tmptime, 1) & ":" & Right$(tmptime, 2) & " " & Tmp
                                    atime = FormatDateTime(tmptime, vbShortTime)
                                ElseIf Len(Trim$(tmptime)) = 4 Then
                                    tmptime = Left$(tmptime, 2) & ":" & Right$(tmptime, 2) & " " & Tmp
                                    atime = FormatDateTime(tmptime, vbShortTime)
                                End If
                            Else
                                atime = myObj.FlightArrTime(k)
                            End If
                            
                            'Calculate arrival date
                            If InStr(1, myObj.FlightArrTime(k), "+", 1) > 0 Then
                                arrivedate = DateAdd("d", 1, myObj.FlightDate(k))
                            ElseIf dtime < atime Then
                                arrivedate = DateAdd("d", 1, myObj.FlightDate(k))
                            Else
                                arrivedate = myObj.FlightDate(k)
                            End If
                            
                            If validPNR Then
                                l = l + 1
                                grdflights(0).Rows = l + grdflights(0).FixedRows
                            Else
                                m = m + 1
                                grdflights(1).Rows = m + grdflights(1).FixedRows
                            End If
                            If validPNR Then
                                'write to grid 0
                                grdflights(0).TextMatrix(l, 1) = myObj.Leg(k)
                                grdflights(0).TextMatrix(l, 2) = mId(myObj.Reference(k), 12)    'PNR
                                grdflights(0).TextMatrix(l, 3) = mId(myObj.Reference(k), 1, 5)  'trip_id
                                grdflights(0).TextMatrix(l, 4) = myObj.FlightCarrier(k)
                                grdflights(0).TextMatrix(l, 5) = myObj.FlightNumber(k)
                                grdflights(0).TextMatrix(l, 6) = myObj.FlightClass(k)
                                grdflights(0).TextMatrix(l, 7) = myObj.FlightDate(k)
                                grdflights(0).TextMatrix(l, 8) = myObj.FlightDepCity(k)
                                grdflights(0).TextMatrix(l, 9) = myObj.FlightArrCity(k)
                                grdflights(0).TextMatrix(l, 10) = dtime
                                grdflights(0).TextMatrix(l, 11) = atime
                                grdflights(0).TextMatrix(l, 12) = myObj.FlightStatus(k)
                                txtSQL = "SELECT departure_date, departure_time, arrival_date, arrival_time FROM trip_air_view WHERE trip_id = " & mId(myObj.Reference(k), 1, 5) & " AND pnr = '" & mId(myObj.Reference(k), 12) & "' AND airline_code = '" & myObj.FlightCarrier(k) & "' AND orig = '" & myObj.FlightDepCity(k) & "' AND dest = '" & myObj.FlightArrCity(k) & "'"
                                If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
                                    grdflights(0).TextMatrix(l, 13) = Abs(DateDiff("n", FormatDateTime(RECSET(0)("departure_time"), vbShortTime), FormatDateTime(dtime, vbShortTime)))
                                    grdflights(0).TextMatrix(l, 14) = Abs(DateDiff("n", FormatDateTime(RECSET(0)("arrival_time"), vbShortTime), FormatDateTime(atime, vbShortTime)))
                                End If
                            Else
                                'write to grid 1
                                grdflights(1).TextMatrix(m, 1) = myObj.Leg(k)
                                grdflights(1).TextMatrix(m, 2) = mId(myObj.Reference(k), 12)
                                grdflights(1).TextMatrix(m, 3) = mId(myObj.Reference(k), 1, 5)
                                grdflights(1).TextMatrix(m, 4) = myObj.FlightCarrier(k)
                                grdflights(1).TextMatrix(m, 5) = myObj.FlightNumber(k)
                                grdflights(1).TextMatrix(m, 6) = myObj.FlightClass(k)
                                grdflights(1).TextMatrix(m, 7) = myObj.FlightDate(k)
                                grdflights(1).TextMatrix(m, 8) = myObj.FlightDepCity(k)
                                grdflights(1).TextMatrix(m, 9) = myObj.FlightArrCity(k)
                                grdflights(1).TextMatrix(m, 10) = dtime
                                grdflights(1).TextMatrix(m, 11) = atime
                                grdflights(1).TextMatrix(m, 12) = myObj.FlightStatus(k)
                                txtSQL = "SELECT departure_date, departure_time, arrival_date, arrival_time FROM trip_air_view WHERE trip_id = " & mId(myObj.Reference(k), 1, 5) & " AND pnr = '" & mId(myObj.Reference(k), 12) & "' AND airline_code = '" & myObj.FlightCarrier(k) & "' AND orig = '" & myObj.FlightDepCity(k) & "' AND dest = '" & myObj.FlightArrCity(k) & "'"
                                If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
                                    grdflights(1).TextMatrix(m, 13) = Abs(DateDiff("n", FormatDateTime(RECSET(0)("departure_time"), vbShortTime), FormatDateTime(dtime, vbShortTime)))
                                    grdflights(1).TextMatrix(m, 14) = Abs(DateDiff("n", FormatDateTime(RECSET(0)("arrival_time"), vbShortTime), FormatDateTime(atime, vbShortTime)))
'                                    If grdflights(1).TextMatrix(m, 13) >= 100 Then
'                                        mins = Mid(grdflights(1).TextMatrix(m, 13), 1, 1)
'                                        mins = grdflights(1).TextMatrix(m, 13) - mins * 100
'                                        grdflights(1).TextMatrix(m, 13) = mins
'                                    End If
'                                    If grdflights(1).TextMatrix(m, 14) >= 100 Then
'                                        mins = Mid(grdflights(1).TextMatrix(m, 14), 1, 1)
'                                        mins = grdflights(1).TextMatrix(m, 14) - mins * 100
'                                        grdflights(1).TextMatrix(m, 14) = mins
'                                    End If
                                End If
                            End If
                        Next k
                        i = j
                    Next i
                    grdflights(0).Refresh
                    grdflights(1).Refresh
                Else
                    Call MsgBox("No Records were Placed on the Success Que.", vbExclamation, GetAppTitle)
                End If
            End If
            myObj.Disconnect
        Else
            Call MsgBox("Unable To Connect To Server.  Please Contact Your IS Department.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
    Case 2:     'Save
        
        myObj.address = txt(7).Text
        myObj.Port = txt(5).Text
        myObj.TimeOut = 60
        
        gDB.BeginTrans
        For k = 0 To 1
            If Len(grdflights(k).TextMatrix(1, 1)) > 0 Then
                
                lstref = 0
                lstPNR$ = ""
                
                'Formatting the time and date from sabre to fit gate1's database format
                For i = 1 To grdflights(k).Rows - 1
                    'Calculate departure Time
                    If InStr(grdflights(k).TextMatrix(i, 10), ":") <= 0 Then
                        tmptime = Left$(Trim$(grdflights(k).TextMatrix(i, 10)), Len(Trim$(grdflights(k).TextMatrix(i, 10))) - 1)
                        Tmp = Right$(Trim$(grdflights(k).TextMatrix(i, 10)), 1)
                        If Tmp = "N" Then
                            Tmp = "P"
                        End If
                    
                        If Len(Trim$(tmptime)) = 3 Then
                            tmptime = Left$(tmptime, 1) & ":" & Right$(tmptime, 2) & " " & Tmp
                            dtime = FormatDateTime(tmptime, vbShortTime)
                        ElseIf Len(Trim$(tmptime)) = 4 Then
                            tmptime = Left$(tmptime, 2) & ":" & Right$(tmptime, 2) & " " & Tmp
                            dtime = FormatDateTime(tmptime, vbShortTime)
                        End If
                    Else
                        dtime = grdflights(k).TextMatrix(i, 10)
                    End If
                    'Calculate arrival Time
                    If InStr(grdflights(k).TextMatrix(i, 11), ":") <= 0 Then
                        If InStr(1, grdflights(k).TextMatrix(i, 11), "+") > 0 Then
                            tmptime = Left$(Trim$(grdflights(k).TextMatrix(i, 11)), Len(Trim$(grdflights(k).TextMatrix(i, 11))) - 3)
                            Tmp = Right$(Trim$(grdflights(k).TextMatrix(i, 11)), 3)
                            Tmp = Left$(Tmp, 1)
                        Else
                            tmptime = Left$(Trim$(grdflights(k).TextMatrix(i, 11)), Len(Trim$(grdflights(k).TextMatrix(i, 11))) - 1)
                            Tmp = Right$(Trim$(grdflights(k).TextMatrix(i, 11)), 1)
                        End If
                    
                        If Tmp = "N" Then
                            Tmp = "P"
                        End If
                    
                        If Len(Trim$(tmptime)) = 3 Then
                            tmptime = Left$(tmptime, 1) & ":" & Right$(tmptime, 2) & " " & Tmp
                            atime = FormatDateTime(tmptime, vbShortTime)
                        ElseIf Len(Trim$(tmptime)) = 4 Then
                            tmptime = Left$(tmptime, 2) & ":" & Right$(tmptime, 2) & " " & Tmp
                            atime = FormatDateTime(tmptime, vbShortTime)
                        End If
                    Else
                        atime = grdflights(k).TextMatrix(i, 11)
                    End If
                    'Calculate arrival date
                    If InStr(1, grdflights(k).TextMatrix(i, 11), "+", 1) > 0 Then
                        arrivedate = DateAdd("d", 1, grdflights(k).TextMatrix(i, 7))
                    ElseIf dtime < atime Then
                        arrivedate = DateAdd("d", 1, grdflights(k).TextMatrix(i, 7))
                    Else
                        arrivedate = grdflights(k).TextMatrix(i, 7)
                    End If
                    
                    'Saving into database
                    txtSQL$ = "SELECT airport_id FROM airport WHERE air_code = '" & Trim$(grdflights(k).TextMatrix(i, 8)) & "' "
                    If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
                        departure_id = RECSET(0).Fields(0).Value
                    Else
                        departure_id = 0
                    End If
                    
                    txtSQL$ = "SELECT airport_id FROM airport WHERE air_code = '" & Trim$(grdflights(k).TextMatrix(i, 9)) & "' "
                    If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
                        arrival_id = RECSET(0).Fields(0).Value
                    Else
                        arrival_id = 0
                    End If
                    
                    txtSQL$ = "SELECT supplier_id FROM supplier_air WHERE airline_code = '" & Trim$(grdflights(k).TextMatrix(i, 4)) & "' "
                    If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
                        supplier_id = RECSET(0).Fields(0).Value
                    Else
                        supplier_id = 0
                    End If
                    
                    If Val(lstref) <> Val(grdflights(k).TextMatrix(i, 3)) Then
                        note_id = GetId("NOTE")
                        If k = 0 Then
                            txtSQL$ = "INSERT INTO notes (trip_id, note_id, usr_id, usr_name, note_date, note_text, reminder_date, notation_code, notation_source, status1) VALUES( '" & grdflights(k).TextMatrix(i, 3) & "', '" & note_id & "', 'AIRSERVER', 'AIRSERVER', '" & Format(Now, gDateFmt) & "', 'Minor Schedule Change Processed.', '" & Format(Now, gDateFmt) & "', 0, 'B', 0)"
                            If ATTEMPT(1, TRANSACTION, txtSQL, True) < 0 Then
                                gDB.RollbackTrans
                                Exit Sub
                            End If
                        Else
                            txtSQL$ = "INSERT INTO notes (trip_id, note_id, usr_id, usr_name, note_date, note_text, reminder_date, notation_code, notation_source, status1) VALUES( '" & grdflights(k).TextMatrix(i, 3) & "', '" & note_id & "', 'AIRSERVER', 'AIRSERVER', '" & Format(Now, gDateFmt) & "', 'Major Schedule Change Processed.', '" & Format(Now, gDateFmt) & "', 2, 'B', 0)"
                            If ATTEMPT(1, TRANSACTION, txtSQL, True) < 0 Then
                                gDB.RollbackTrans
                                Exit Sub
                            End If
                        End If
                    End If
                    
                    If lstPNR$ <> Trim$(grdflights(k).TextMatrix(i, 2)) Then
                        txtSQL$ = "DELETE FROM trip_air WHERE trip_id = '" & Trim$(grdflights(k).TextMatrix(i, 3)) & "' AND pnr = '" & Trim$(grdflights(k).TextMatrix(i, 2)) & "'"
                        If ATTEMPT(1, TRANSACTION, txtSQL, True) < 0 Then
                            gDB.RollbackTrans
                            Exit Sub
                        End If
                        order_id = 0
                    End If
                    
                    order_id = order_id + 1
                    txtSQL$ = "INSERT INTO trip_air (trip_id, pnr, flight_no, departure_date, supplier_id, order_id, originating_airport_id, destination_airport_id, departure_time, arrival_date, arrival_time, status, class_of_service, comments, no_seats) " _
                    & "VALUES('" & Trim$(grdflights(k).TextMatrix(i, 3)) & "', '" & Trim$(grdflights(k).TextMatrix(i, 2)) & "', '" & grdflights(k).TextMatrix(i, 5) & "', '" & grdflights(k).TextMatrix(i, 7) & "', " & supplier_id & ", " & order_id & ", " & departure_id & ", " & arrival_id & ", '" & dtime & "', '" & Format(arrivedate, gDateFmt) & "', '" & atime & "', '" & mId(grdflights(k).TextMatrix(i, 12), 1, 2) & "', '" & Format(grdflights(k).TextMatrix(i, 6), gDateFmt) & "', '', '" & mId(grdflights(k).TextMatrix(i, 12), 3) & "')"
                    If ATTEMPT(1, TRANSACTION, txtSQL, True) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                    
                    errlog$ = ""
                    If lstPNR$ <> Trim$(grdflights(k).TextMatrix(i, 2)) Then
                        If k = 1 Then
                            If Len(Trim$(grdflights(k).TextMatrix(i, 2))) > 0 Then
                                If i <> 0 Then
                                    myObj.Reset
                                    sendString = "AS_TransType=EXEC^AS_AllScreens=Y^AS_Cmd01=*" & Trim$(grdflights(k).TextMatrix(i, 2)) & "^AS_Cmd02=6AIRSERVER^AS_Cmd03=QR/" & txt(1).Text & "^AS_Cmd04=QP/" & txt(8).Text & "/1"
                                    If myObj.ConnectToServer Then
                                        myObj.QUERY = sendString
                                        If Not myObj.RunQuery Then   'now parse response
                                            If Len(errlog) > 0 Then
                                                errlog$ = errlog$ & ", "
                                            End If
                                            errlog$ = errlog$ & lstPNR$
                                        End If
                                        myObj.Disconnect
                                    End If
                                End If
                            End If
                        End If
                    End If
                    
                    lstref = Val(grdflights(k).TextMatrix(i, 3))
                    lstPNR$ = Trim$(grdflights(k).TextMatrix(i, 2))
                    
                Next i
            End If
        Next k
        gDB.CommitTrans
        If Len(errlog) > 0 Then
            MsgBox "PNR's '" & errlog$ & "' were not placed successfully on the failure que.", vbOKOnly, GetAppTitle
        End If
        MsgBox "Your Data has been Sucessfully Saved.", vbOKOnly, GetAppTitle
    Case 4:     'Close
        Unload Me
        
    End Select
    
End Sub

Private Sub Form_Load()
    
    grdflights(0).ColWidth(0) = 100
    
    clp$ = "Leg" & vbTab & "PNR" & vbTab & "Reference" & vbTab & "FlightCarrier" & vbTab & "FlightNumber" & vbTab & "FlightClass" & vbTab & "FlightDate" & vbTab & "FlightDepCity" & vbTab & "FlightArrCity" & vbTab & "FlightDepTime" & vbTab & "FlightArrTime" & vbTab & "FlightStatus" & vbTab & "DTimeDiff" & vbTab & "ATimeDiff"
    grdflights(0).Row = 0
    grdflights(0).col = 1
    grdflights(0).ColSel = grdflights(0).Cols - 1
    grdflights(0).clip = clp$
    grdflights(0).Row = 1

    grdflights(1).ColWidth(0) = 100
    
    clp$ = "Leg" & vbTab & "PNR" & vbTab & "Reference" & vbTab & "FlightCarrier" & vbTab & "FlightNumber" & vbTab & "FlightClass" & vbTab & "FlightDate" & vbTab & "FlightDepCity" & vbTab & "FlightArrCity" & vbTab & "FlightDepTime" & vbTab & "FlightArrTime" & vbTab & "FlightStatus" & vbTab & "DTimeDiff" & vbTab & "ATimeDiff"
    grdflights(1).Row = 0
    grdflights(1).col = 1
    grdflights(1).ColSel = grdflights(1).Cols - 1
    grdflights(1).clip = clp$
    grdflights(1).Row = 1
    
    txt(5).Text = gAIRServerPort
    txt(7).Text = gAirServer
    
End Sub
Private Sub txt_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = cv.UCaseAscii(KeyAscii)
End Sub
