VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmFax 
   Caption         =   "Fax"
   ClientHeight    =   5145
   ClientLeft      =   2430
   ClientTop       =   1785
   ClientWidth     =   6975
   LinkTopic       =   "Form1"
   ScaleHeight     =   5145
   ScaleWidth      =   6975
   Begin VB.TextBox txtAttention 
      Height          =   285
      Left            =   1320
      MaxLength       =   50
      TabIndex        =   1
      Top             =   480
      Width           =   3135
   End
   Begin VB.TextBox txtFaxNo 
      Height          =   285
      Left            =   840
      MaxLength       =   30
      TabIndex        =   6
      Top             =   4065
      Width           =   3135
   End
   Begin VB.ComboBox cmbCoverPage 
      Height          =   315
      Left            =   1320
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   0
      Width           =   3135
   End
   Begin VB.TextBox txtMessageText 
      Height          =   1095
      Left            =   240
      MaxLength       =   1000
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   5
      Top             =   2760
      Width           =   6495
   End
   Begin VB.CommandButton cmd 
      Caption         =   "Send Fax"
      Height          =   495
      Index           =   0
      Left            =   1440
      TabIndex        =   7
      Top             =   4560
      Width           =   1575
   End
   Begin VB.CommandButton cmdAttachment 
      Caption         =   "Remove Attachment..."
      Height          =   375
      Index           =   1
      Left            =   3240
      TabIndex        =   4
      Top             =   2040
      Width           =   1935
   End
   Begin VB.ListBox lstAttachment 
      Height          =   645
      Left            =   240
      TabIndex        =   2
      Top             =   1320
      Width           =   6495
   End
   Begin VB.CommandButton cmd 
      Caption         =   "Close"
      Height          =   495
      Index           =   1
      Left            =   3960
      TabIndex        =   8
      Top             =   4560
      Width           =   1575
   End
   Begin VB.CommandButton cmdAttachment 
      Caption         =   "Add Attachment..."
      Height          =   375
      Index           =   0
      Left            =   1080
      TabIndex        =   3
      Top             =   2040
      Width           =   1935
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   6480
      Top             =   120
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label lbl 
      Caption         =   "Attention :"
      Height          =   255
      Index           =   4
      Left            =   480
      TabIndex        =   13
      Top             =   480
      Width           =   735
   End
   Begin VB.Label lbl 
      Caption         =   "Fax # :"
      Height          =   255
      Index           =   3
      Left            =   240
      TabIndex        =   12
      Top             =   4080
      Width           =   495
   End
   Begin VB.Label lbl 
      Caption         =   "Cover Page :"
      Height          =   255
      Index           =   2
      Left            =   240
      TabIndex        =   11
      Top             =   30
      Width           =   1095
   End
   Begin VB.Label lbl 
      Caption         =   "Message Text :"
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   10
      Top             =   2520
      Width           =   1215
   End
   Begin VB.Label lbl 
      Caption         =   "List of Attachments to include in fax :"
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   9
      Top             =   1080
      Width           =   2775
   End
End
Attribute VB_Name = "frmFax"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Const QuickFaxDir = "c:\program files\quickfax\delivery\"

Private Sub cmd_Click(Index As Integer)
Dim i As Integer
Dim fso As New FileSystemObject
Dim txtFile As Object
Dim attachment As Object
Dim attachFilename
Dim RetVal As Integer

On Error GoTo Err:

    'Send Fax
    If Index = 0 Then
        If Trim$(txtFaxNo) = "" Or Not IsNumeric(txtFaxNo) Then
            MsgBox "Incorrect Fax Number"
            Exit Sub
        End If
        Set txtFile = fso.CreateTextFile(QuickFaxDir & "faxcontrol.ctl", True)
        txtFile.WriteLine ("!FXW")
        'If there are attachments to fax
        If lstAttachment.ListCount > 0 Then
            'Copy the attachments to the quickfax directory
            For i = 0 To lstAttachment.ListCount - 1
                Set attachment = fso.GetFile(Trim$(lstAttachment.List(i)))
                'If the file already exists in the quickfax directory then delete it
                'Set tmpFile = fso.GetFile(QuickFaxDir & Right$(lstAttachment.List(i), Len(lstAttachment.List(i)) - InStrRev(lstAttachment.List(i), "\")))
                'If Not vb6IsNull(tmpFile) Then
                '    tmpFile.Delete
                'End If
                attachment.Copy (QuickFaxDir)
                attachFilename = Right$(lstAttachment.List(i), Len(lstAttachment.List(i)) - InStrRev(lstAttachment.List(i), "\"))
                txtFile.WriteLine ("!ExtAttachment,""" & attachFilename & """,""" & QuickFaxDir & attachFilename & """")
            Next i
        End If
        txtFile.WriteLine ("!Passthrough")
        txtFile.WriteLine ("fax=" & Trim$(txtFaxNo))
        If Trim$(txtAttention) <> "" Then
            txtFile.WriteLine ("ref=" & Trim$(txtAttention))
        End If
        txtFile.WriteLine ("!Passthrough-END")
        txtFile.WriteLine ("!FXW-END")
        txtFile.Close
        'Send Fax
        RetVal = Shell(QuickFaxDir & "FXWCSEND.EXE FAXCONTROL.CTL")
        MsgBox "Fax successfully sent!"
    Else
        'Exit
        Unload Me
    End If
    
    Exit Sub
    
Err:
    Ehandler Err.Number, Err.Description, "Error with faxing. Inform Helpdesk."
    Exit Sub
End Sub

Private Sub cmdAttachment_Click(Index As Integer)
    'Add Attachment
    If Index = 0 Then
        'Display the Open dialog box
        CommonDialog1.ShowOpen
        'Add selected file to list
        If CommonDialog1.Filename <> "" Then
            lstAttachment.AddItem CommonDialog1.Filename
        End If
    Else
        If lstAttachment.ListIndex > -1 Then
            lstAttachment.RemoveItem (lstAttachment.ListIndex)
        End If
    End If
End Sub

Private Sub Form_Load()
    txtMessageText = ""
    txtFaxNo = ""
End Sub
