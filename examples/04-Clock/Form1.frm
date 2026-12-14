VERSION 5.00
Begin VB.Form Form1
   Caption         =   "Clock"
   ClientHeight    =   1500
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   3000
   Begin VB.Label lblTime
      Caption         =   ""
      Height          =   400
      Left            =   120
      Top             =   120
      Width           =   2000
   End
   Begin VB.Label lblDate
      Caption         =   ""
      Height          =   400
      Left            =   120
      Top             =   600
      Width           =   2000
   End
   Begin VB.Timer Timer1
      Enabled         =   -1
      Interval        =   1000
      Left            =   2400
      Top             =   120
   End
End
Option Explicit

Private Sub Form_Load()
    Timer1.Interval = 1000
    Timer1.Enabled = True
    UpdateClock
End Sub

Private Sub Timer1_Timer()
    UpdateClock
End Sub

Private Sub UpdateClock()
    lblTime.Caption = Format(Now, "HH:mm:ss")
    lblDate.Caption = Format(Date, "yyyy-MM-dd")
End Sub
