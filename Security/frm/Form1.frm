VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomctl.ocx"
Begin VB.Form Form1 
   Caption         =   "Form1"
   ClientHeight    =   4080
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6180
   LinkTopic       =   "Form1"
   ScaleHeight     =   4080
   ScaleWidth      =   6180
   StartUpPosition =   3  'Windows Default
   Begin VB.OptionButton Option4 
      Caption         =   "Option4"
      Height          =   615
      Left            =   3120
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   3120
      Width           =   615
   End
   Begin VB.OptionButton Option3 
      Caption         =   "Option3"
      Height          =   615
      Left            =   2280
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   3120
      Width           =   615
   End
   Begin VB.OptionButton Option2 
      Caption         =   "Option2"
      Height          =   615
      Left            =   1440
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   3120
      Width           =   615
   End
   Begin VB.OptionButton Option1 
      Caption         =   "Option1"
      Height          =   615
      Left            =   600
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   3120
      Width           =   615
   End
   Begin VB.TextBox Text1 
      Height          =   375
      Left            =   2760
      TabIndex        =   4
      Text            =   "Text1"
      Top             =   2640
      Width           =   2655
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Command2"
      Height          =   375
      Left            =   1320
      TabIndex        =   3
      Top             =   2640
      Width           =   975
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   375
      Left            =   240
      TabIndex        =   2
      Top             =   2640
      Width           =   975
   End
   Begin MSComctlLib.ImageCombo ImageCombo1 
      Height          =   330
      Left            =   720
      TabIndex        =   1
      Top             =   2160
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   582
      _Version        =   393216
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      Text            =   "ImageCombo1"
   End
   Begin MSComctlLib.TreeView TreeView1 
      Height          =   2175
      Left            =   3600
      TabIndex        =   0
      Top             =   240
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   3836
      _Version        =   393217
      Style           =   7
      Appearance      =   1
   End
   Begin VB.Timer Timer1 
      Left            =   240
      Top             =   360
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   0
      Top             =   960
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   393216
   End
   Begin VB.Image Image1 
      Height          =   375
      Index           =   0
      Left            =   120
      Top             =   1680
      Visible         =   0   'False
      Width           =   375
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

      Private Declare Function SendMessage Lib "user32" Alias _
        "SendMessageA" (ByVal hwnd As Long, _
        ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long
      Dim mfX As Single
      Dim mfY As Single
      Dim moNode As Node
      Dim m_iScrollDir As Integer 'Which way to scroll
      Dim mbFlag As Boolean

      Private Sub Form_DragOver(Source As Control, x As Single, y As _
        Single, State As Integer)
         If Source.Name = "TreeView1" Then
            Timer1.Enabled = False
         End If
      End Sub

      Private Sub Form_Load()
         Dim i As Integer
         Dim n As Integer
         Timer1.Enabled = False
         Timer1.Interval = 200
         LoadImageList
         TreeView1.Style = tvwTreelinesPlusMinusPictureText
         TreeView1.ImageList = ImageList1
         'Populate TreeView controls
         For i = 1 To 50
           TreeView1.Nodes.Add Text:="Node " & i, Image:=1, _
              SelectedImage:=2
         Next i
         For i = 1 To 50
           For n = 1 To 5
              TreeView1.Nodes.Add Relative:=i, Relationship:=tvwChild, _
               Text:="Child Node " & n, _
               Image:=1, SelectedImage:=2
           Next n
         Next i
      End Sub

      Private Sub Timer1_Timer()
         Set TreeView1.DropHighlight = TreeView1.HitTest(mfX, mfY)
         If m_iScrollDir = -1 Then 'Scroll Up
         ' Send a WM_VSCROLL message 0 is up and 1 is down
           SendMessage TreeView1.hwnd, 277&, 0&, vbNull
         Else 'Scroll Down
           SendMessage TreeView1.hwnd, 277&, 1&, vbNull
         End If
      End Sub

      Private Sub TreeView1_DragDrop(Source As Control, x As Single, _
        y As Single)
      ' If you were moving the Node you dragged to be the child
      ' of the Node you dropped it on, you would need to
      ' make moNode the selected Node after you made it a child

        If Not TreeView1.DropHighlight Is Nothing Then
          MsgBox moNode.Text & " was dropped on " & _
          TreeView1.DropHighlight.Text
        End If
        Set TreeView1.DropHighlight = Nothing
        Set moNode = Nothing
        Timer1.Enabled = False
      End Sub

      Private Sub TreeView1_DragOver(Source As Control, x As Single, _
      y As Single, State As Integer)
        Set TreeView1.DropHighlight = TreeView1.HitTest(x, y)
        mfX = x
        mfY = y
        If y > 0 And y < 100 Then 'scroll up
          m_iScrollDir = -1
          Timer1.Enabled = True
        ElseIf y > (TreeView1.Height - 200) And y < TreeView1.Height Then
        'scroll down
          m_iScrollDir = 1
          Timer1.Enabled = True
        Else
          Timer1.Enabled = False
        End If
      End Sub

      Private Sub TreeView1_MouseUp(Button As Integer, Shift As Integer, _
      x As Single, y As Single)
       Timer1.Enabled = False
      End Sub

      Private Sub TreeView1_MouseDown(Button As Integer, Shift As _
      Integer, x As Single, y As Single)
       TreeView1.DropHighlight = TreeView1.HitTest(x, y)
       'Make sure we are over a Node
       If Not TreeView1.DropHighlight Is Nothing Then
          TreeView1.SelectedItem = TreeView1.HitTest(x, y)
          Set moNode = TreeView1.SelectedItem ' Set the item being dragged.
       End If
       Set TreeView1.DropHighlight = Nothing
      End Sub

      Private Sub TreeView1_MouseMove(Button As Integer, Shift As _
      Integer, x As Single, y As Single)
       If Button = vbLeftButton Then
          TreeView1.DragIcon = TreeView1.SelectedItem.CreateDragImage
          TreeView1.Drag vbBeginDrag
       End If
      End Sub

Private Sub LoadImageList()

    Dim pIdx        As Integer
    Dim i           As Integer
    Dim j           As Integer
    Dim ctl         As Image
    
    On Error GoTo LIL_ERR
    
    pIdx = 1
    
    LII pIdx, "find", "find.bmp"
    LII pIdx, "new", "new.bmp"
    LII pIdx, "disabled", "disabled.bmp"
    LII pIdx, "enabled", "enabled.bmp"
    LII pIdx, "smopen", "smopen.bmp"
    LII pIdx, "smprint", "smprint.bmp"
    LII pIdx, "smsave", "smsave.bmp"
    LII pIdx, "lgopen", "lgopen.bmp"
    LII pIdx, "lgprint", "lgprint.bmp"
    LII pIdx, "lgsave", "lgsave.bmp"
    LII pIdx, "report", "report.bmp"
    LII pIdx, "form", "form.bmp"
    LII pIdx, "module", "wizard.bmp"
    LII pIdx, "application", "apps.bmp"
    LII pIdx, "menu", "menu.bmp"
    LII pIdx, "allobjects", "shape.bmp"
    LII pIdx, "closed", "clsdfold.bmp"
    LII pIdx, "open", "expand.bmp"
    
    With Me.ImageList1
        For i = 1 To .ListImages.Count - 1
            j = i - 1
            Load Image1(i)
            Image1(i).Left = Image1(j).Left
            Image1(i).Width = Image1(j).Width
            Image1(i).Top = Image1(j).Top + Image1(j).Height + 50
        Next i
        For i = 0 To .ListImages.Count - 1
            Me.Image1(i).Picture = Me.ImageList1.ListImages(i + 1).Picture
            Me.Image1(i).Visible = True
        Next i
    End With
LIL_END:
    Exit Sub
LIL_ERR:
    MsgBox Err.Description, vbInformation, "Error: " & Err.Number
    GoTo LIL_END
End Sub
Private Sub LII(pIdx As Integer, pKey As String, pTxt As String)
    Dim x       As String
    Dim i       As Long
    
    On Error Resume Next
    
    x = gc_GraphicsFolder & pTxt
    i = Len(Dir(x))
    Me.ImageList1.ListImages.Add _
        pIdx, pKey, LoadPicture(x)
    If Err <> 0 Then
        MsgBox Err.Description, vbInformation, "Error: " & Err.Number
    Else
        pIdx = pIdx + 1
    End If
End Sub
