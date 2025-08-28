VERSION 5.00
Begin VB.MDIForm mdiARScheduler 
   BackColor       =   &H8000000C&
   Caption         =   "Odyssey Report Scheduler"
   ClientHeight    =   5280
   ClientLeft      =   165
   ClientTop       =   450
   ClientWidth     =   8715
   Icon            =   "mdiARScheduler.frx":0000
   LinkTopic       =   "MDIForm1"
   StartUpPosition =   3  'Windows Default
   Begin VB.Timer timerMDI 
      Interval        =   30
      Left            =   960
      Top             =   840
   End
End
Attribute VB_Name = "mdiARScheduler"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

