VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomctl.ocx"
Begin VB.Form Form2 
   Caption         =   "Form2"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5400
   LinkTopic       =   "Form2"
   ScaleHeight     =   3195
   ScaleWidth      =   5400
   StartUpPosition =   3  'Windows Default
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   2520
      Top             =   120
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   393216
   End
   Begin VB.OptionButton Option4 
      Caption         =   "Option4"
      Height          =   615
      Left            =   2880
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   1320
      Width           =   615
   End
   Begin VB.OptionButton Option3 
      Caption         =   "Option3"
      Height          =   615
      Left            =   2040
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   1320
      Width           =   615
   End
   Begin VB.OptionButton Option2 
      Caption         =   "Option2"
      Height          =   615
      Left            =   1200
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   1320
      Width           =   615
   End
   Begin VB.OptionButton Option1 
      Caption         =   "Option1"
      Height          =   615
      Left            =   360
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   1320
      Width           =   615
   End
   Begin VB.TextBox Text1 
      Height          =   375
      Left            =   2520
      TabIndex        =   3
      Text            =   "Text1"
      Top             =   840
      Width           =   2655
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Command2"
      Height          =   375
      Left            =   1080
      TabIndex        =   2
      Top             =   840
      Width           =   975
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   375
      Left            =   0
      TabIndex        =   1
      Top             =   840
      Width           =   975
   End
   Begin MSComctlLib.ImageCombo ImageCombo1 
      Height          =   330
      Left            =   480
      TabIndex        =   0
      Top             =   360
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   582
      _Version        =   393216
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      Text            =   "ImageCombo1"
   End
End
Attribute VB_Name = "Form2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Command1_Click()
'Add a new ComboItem to the ImageCombo
   Dim sItemKey As String
   Dim sText As String
   Dim i As Integer
   Static iCount As Integer
   sText = InputBox("Enter Text for new ComboItem")
   If Len(sText) > 0 Then
      iCount = iCount + 1
      sItemKey = "I00" & Str(iCount)
      'If you don't have a selected image you will not see an
      'image when the item is selected.
      'Get the image you want to use.
      i = SelectPic
      ImageCombo1.ComboItems.Add , sItemKey, sText, _
       i, i, Val(Text1.Text)
      'Make the ComboItem you just added the selected item.
      ImageCombo1.SelectedItem = ImageCombo1.ComboItems(sItemKey)
      'Make sure the Remove button is enabled.
      Command2.Enabled = True
   End If
End Sub

Private Sub Command2_Click()
'Remove the selected ComboItem.
   Dim i As Integer
   i = ImageCombo1.SelectedItem.Index
   ImageCombo1.ComboItems.Remove i
   'Make the first ComboItem the select item if there is one.
   If ImageCombo1.ComboItems.Count > 0 Then
     ImageCombo1.SelectedItem = ImageCombo1.ComboItems(1)
   Else
     ImageCombo1.Text = ""
     ImageCombo1.Refresh 'clear the image
     Command2.Enabled = False
   End If
End Sub

Private Sub Form_Load()
    Dim pIdx    As Integer
    
    pIdx = 1
    LII pIdx, "report", "report.bmp"
    LII pIdx, "form", "form.bmp"
    LII pIdx, "module", "wizard.bmp"
    LII pIdx, "application", "apps.bmp"

  ImageCombo1.ImageList = ImageList1
  Command1.Caption = "Add"
  Command2.Caption = "Remove"
  Option1.Caption = ""
  Option2.Caption = ""
  Option3.Caption = ""
  Option4.Caption = ""
  Option1.Picture = ImageList1.ListImages(1).Picture
  Option2.Picture = ImageList1.ListImages(2).Picture
  Option3.Picture = ImageList1.ListImages(3).Picture
  Option4.Picture = ImageList1.ListImages(4).Picture
  Text1.Text = 1
  ImageCombo1.Text = ""
  Command2.Enabled = False
  Option1.Value = True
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
Private Function SelectPic() As Integer
'Find out which OptionButton is selected and use that
'image in the ImageCombo that you are adding.
  Dim i As Integer
  Dim b As Boolean
  b = True
  Select Case b
    Case Option1.Value
      i = 1
    Case Option2.Value
      i = 2
    Case Option3.Value
      i = 3
    Case Option4.Value
      i = 4
  End Select
  SelectPic = i
End Function


