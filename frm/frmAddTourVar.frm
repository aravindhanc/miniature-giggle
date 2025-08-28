VERSION 5.00
Begin VB.Form frmAddTourVar 
   Caption         =   "Add Tour Variation"
   ClientHeight    =   6105
   ClientLeft      =   75
   ClientTop       =   405
   ClientWidth     =   6555
   LinkTopic       =   "Form1"
   ScaleHeight     =   6105
   ScaleWidth      =   6555
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   12
      Left            =   3720
      TabIndex        =   5
      Top             =   3000
      Width           =   1575
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   10
      Left            =   3720
      TabIndex        =   3
      Top             =   2640
      Width           =   1575
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   11
      Left            =   1320
      TabIndex        =   4
      Top             =   3000
      Width           =   855
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   9
      Left            =   1320
      TabIndex        =   2
      Top             =   2640
      Width           =   855
   End
   Begin VB.OptionButton opt 
      Caption         =   $"frmAddTourVar.frx":0000
      Height          =   555
      Index           =   1
      Left            =   240
      TabIndex        =   6
      ToolTipText     =   $"frmAddTourVar.frx":00B0
      Top             =   3840
      Width           =   6255
   End
   Begin VB.OptionButton opt 
      Caption         =   "If the entire Variation Package is to be included in this Tour Series, select this option."
      Height          =   435
      Index           =   0
      Left            =   240
      TabIndex        =   1
      Top             =   2040
      Width           =   6135
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Cancel"
      Height          =   375
      Index           =   1
      Left            =   4200
      TabIndex        =   12
      Top             =   5640
      Width           =   975
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "OK"
      Height          =   375
      Index           =   0
      Left            =   3120
      TabIndex        =   11
      Top             =   5640
      Width           =   975
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   0
      Left            =   1320
      TabIndex        =   0
      ToolTipText     =   $"frmAddTourVar.frx":0140
      Top             =   720
      Width           =   855
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   6
      Left            =   3720
      TabIndex        =   10
      Top             =   5160
      Width           =   1575
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   5
      Left            =   1320
      TabIndex        =   9
      Top             =   5160
      Width           =   855
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   2
      Left            =   3720
      TabIndex        =   8
      Top             =   4800
      Width           =   1575
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   1
      Left            =   1320
      TabIndex        =   7
      Top             =   4800
      Width           =   855
   End
   Begin VB.Label Label1 
      Caption         =   "Combination Day Range:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   26
      Top             =   3480
      Width           =   2655
   End
   Begin VB.Label lbl 
      Caption         =   "Time (hh:mm):"
      Height          =   255
      Index           =   12
      Left            =   2400
      TabIndex        =   25
      Top             =   3000
      Width           =   1215
   End
   Begin VB.Label lbl 
      Caption         =   "Time (hh:mm):"
      Height          =   255
      Index           =   10
      Left            =   2400
      TabIndex        =   24
      Top             =   2640
      Width           =   1215
   End
   Begin VB.Label lbl 
      Caption         =   "End Day:"
      Height          =   255
      Index           =   11
      Left            =   240
      TabIndex        =   23
      Top             =   3000
      Width           =   735
   End
   Begin VB.Label lbl 
      Caption         =   "Start Day:"
      Height          =   255
      Index           =   9
      Left            =   240
      TabIndex        =   22
      Top             =   2640
      Width           =   735
   End
   Begin VB.Line Line6 
      BorderColor     =   &H80000005&
      X1              =   0
      X2              =   5175
      Y1              =   4560
      Y2              =   4560
   End
   Begin VB.Line Line5 
      BorderColor     =   &H80000003&
      X1              =   0
      X2              =   5175
      Y1              =   4545
      Y2              =   4545
   End
   Begin VB.Label lbl 
      Caption         =   "Tour Joining Day:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   21
      ToolTipText     =   $"frmAddTourVar.frx":026A
      Top             =   120
      Width           =   1935
   End
   Begin VB.Label lbl 
      Caption         =   "Package Day Range:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   3
      Left            =   240
      TabIndex        =   20
      ToolTipText     =   $"frmAddTourVar.frx":03C0
      Top             =   1200
      Width           =   2055
   End
   Begin VB.Line Line4 
      BorderColor     =   &H80000005&
      X1              =   0
      X2              =   5175
      Y1              =   1095
      Y2              =   1095
   End
   Begin VB.Line Line3 
      BorderColor     =   &H8000000C&
      X1              =   0
      X2              =   5160
      Y1              =   1080
      Y2              =   1080
   End
   Begin VB.Label lbl 
      Caption         =   "Enter the Day Number this Variation joins the precursor Tour."
      Height          =   255
      Index           =   1
      Left            =   195
      TabIndex        =   19
      Top             =   480
      Width           =   4815
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000014&
      X1              =   0
      X2              =   5175
      Y1              =   5535
      Y2              =   5535
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000010&
      X1              =   0
      X2              =   5175
      Y1              =   5520
      Y2              =   5520
   End
   Begin VB.Label lbl 
      Caption         =   "The following fields represent the range of package layout items to include on this tour. "
      Height          =   375
      Index           =   4
      Left            =   195
      TabIndex        =   18
      Top             =   1560
      Width           =   6255
   End
   Begin VB.Label lbl 
      Caption         =   "Time (hh:mm):"
      Height          =   255
      Index           =   8
      Left            =   2400
      TabIndex        =   17
      Top             =   5160
      Width           =   1215
   End
   Begin VB.Label lbl 
      Caption         =   "End Day:"
      Height          =   255
      Index           =   6
      Left            =   240
      TabIndex        =   16
      Top             =   5160
      Width           =   975
   End
   Begin VB.Label lbl 
      Caption         =   "Time (hh:mm):"
      Height          =   255
      Index           =   7
      Left            =   2400
      TabIndex        =   15
      Top             =   4800
      Width           =   1215
   End
   Begin VB.Label lbl 
      Caption         =   "Start Day:"
      Height          =   255
      Index           =   5
      Left            =   240
      TabIndex        =   14
      Top             =   4800
      Width           =   975
   End
   Begin VB.Label lbl 
      Caption         =   "Day:"
      Height          =   255
      Index           =   2
      Left            =   240
      TabIndex        =   13
      Top             =   720
      Width           =   615
   End
End
Attribute VB_Name = "frmAddTourVar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub cmdMain_Click(Index As Integer)
Dim error As String

    Select Case Index:
    Case 0: 'return values to frmTourAuto
        
        If Len(txt(0).Text) < 1 Or Not IsNumeric(txt(0).Text) Then
            Call MsgBox("Please enter a valid Tour Start Day.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        
        If opt(0).Value = True Then
            validate_time txt(10).Text
            error = validate_time(txt(10).Text)
            If Len(error) > 0 Then
                Call MsgBox(error & " Please try again or click Cancel to exit process.", vbOKOnly + vbCritical, GetAppTitle)
                Exit Sub
            End If
            
            validate_time txt(12).Text
            error = validate_time(txt(12).Text)
            If Len(error) > 0 Then
                Call MsgBox(error & " Please try again or click Cancel to exit process.", vbOKOnly + vbCritical, GetAppTitle)
                Exit Sub
            End If
            frmTourAuto.lbl(0).Tag = txt(0).Text
            frmTourAuto.lbl(1).Tag = txt(9).Text
            frmTourAuto.lbl(2).Tag = txt(10).Text
            frmTourAuto.lbl(3).Tag = txt(11).Text
            frmTourAuto.lbl(4).Tag = txt(12).Text
        Else
            validate_time txt(2).Text
            error = validate_time(txt(2).Text)
            If Len(error) > 0 Then
                Call MsgBox(error & " Please try again or click Cancel to exit process.", vbOKOnly + vbCritical, GetAppTitle)
                Exit Sub
            End If
            validate_time txt(6).Text
            error = validate_time(txt(6).Text)
            If Len(error) > 0 Then
                Call MsgBox(error & " Please try again or click Cancel to exit process.", vbOKOnly + vbCritical, GetAppTitle)
                Exit Sub
            End If
            frmTourAuto.lbl(0).Tag = txt(0).Text
            frmTourAuto.lbl(1).Tag = txt(1).Text
            frmTourAuto.lbl(2).Tag = txt(2).Text
            frmTourAuto.lbl(3).Tag = txt(5).Text
            frmTourAuto.lbl(4).Tag = txt(6).Text
        End If
        frmTourAuto.lbl(7).Tag = ""
    Case 1: 'cancel
            frmTourAuto.lbl(7).Tag = "x"
    End Select
        Unload Me
End Sub

Private Sub Form_Activate()
Dim txtSQL$

    Me.Caption = Me.Caption & " " & Me.Tag

    txt(9).Text = 1 'start day
    txt(10).Text = "05:00"
    txt(12).Text = "22:00"
    txtSQL$ = "select no_days from package_header where package_id = " & Me.Tag
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        If Not vb6IsNull(RECSET(0)("no_days")) Then
            txt(11).Text = RECSET(0)("no_days") 'end day
        End If
    End If
    
    
'KC MOD 457
'Remove default times
'    txtSQL$ = "select min(start_time) as s_time from package_detail_supplier where start_day = 1 and package_id = " & Me.Tag
'    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
'        If Not vb6IsNull(RECSET(0)("s_time")) Then
'            txt(10).text = Format(RECSET(0)("s_time"), "hh:mm")
'        Else
'            txt(10).text = "08:00"
'        End If
'    End If
'    txtSQL$ = "select  max(start_time) as e_time from package_detail_supplier, package_header where start_day = package_header.no_days and package_detail_supplier.package_id = package_header.package_id and package_header.package_id = " & Me.Tag
'    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
'        If Not vb6IsNull(RECSET(0)("e_time")) Then
'            txt(12).text = Format(RECSET(0)("e_time"), "hh:mm")
'        Else
'            txt(12).text = "18:00"
'        End If
'    End If
    
End Sub

Private Sub Form_Load()

    'default option as entire Variation Package range
    opt(0).Value = True
    
    'disable labels and boxes for entering
    'day ranges
    
    lbl(5).enabled = False
    lbl(6).enabled = False
    lbl(7).enabled = False
    lbl(8).enabled = False

    txt(1).enabled = False
    txt(2).enabled = False
    txt(5).enabled = False
    txt(6).enabled = False
    
    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub opt_Click(Index As Integer)

    Select Case Index:
    Case 0: 'include entire Variation Package
    
        lbl(5).enabled = False
        lbl(6).enabled = False
        lbl(7).enabled = False
        lbl(8).enabled = False
    
        txt(1).enabled = False
        txt(2).enabled = False
        txt(5).enabled = False
        txt(6).enabled = False
        
        lbl(9).enabled = True
        lbl(10).enabled = True
        lbl(11).enabled = True
        lbl(12).enabled = True

        txt(9).enabled = True
        txt(10).enabled = True
        txt(11).enabled = True
        txt(12).enabled = True
        
    
    Case 1: 'include a range from Variation Package
    
        lbl(5).enabled = True
        lbl(6).enabled = True
        lbl(7).enabled = True
        lbl(8).enabled = True
    
        txt(1).enabled = True
        txt(2).enabled = True
        txt(5).enabled = True
        txt(6).enabled = True
         
        lbl(9).enabled = False
        lbl(10).enabled = False
        lbl(11).enabled = False
        lbl(12).enabled = False

        txt(9).enabled = False
        txt(10).enabled = False
        txt(11).enabled = False
        txt(12).enabled = False

    
    End Select
End Sub

Private Sub txt_LostFocus(Index As Integer)
Dim error As String

    Select Case Index
    Case 2, 6, 10, 12:  'if time case
        'ph mod1593 30.05.2005 Add colon to time format if missing.
        If Len(txt(Index).Text) > 0 Then
            If InStr(txt(Index).Text, ":") = 0 Then
                If Left(txt(Index).Text, 1) >= 0 And Len(txt(Index).Text) >= 4 Then
                    txt(Index).Text = Left(txt(Index).Text, 2) & ":" & mId(txt(Index).Text, 3)
                Else
                    txt(Index).Text = Left(txt(Index).Text, 1) & ":" & mId(txt(Index).Text, 2)
                End If
            End If
            error = validate_time(txt(Index).Text)
            If Len(error) > 0 Then
                Call MsgBox(error & " Please try again or click Cancel to exit process.", vbOKOnly + vbCritical, GetAppTitle)
            End If
        End If
    End Select
    
End Sub
