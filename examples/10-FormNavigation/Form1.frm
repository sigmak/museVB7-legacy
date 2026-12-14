VERSION 5.00
Begin VB.Form Form1
   Caption         =   "Main Form"
   ClientHeight    =   2000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4000
   Begin VB.Label lblTitle
      Caption         =   "Main form"
      Height          =   300
      Left            =   120
      Top             =   120
      Width           =   2000
   End
   Begin VB.CommandButton cmdOpenDetail
      Caption         =   "Open Detail"
      Height          =   300
      Left            =   120
      Top             =   600
      Width           =   1200
   End
End
Option Explicit

Private Sub Form_Load()
    CurrentForm = "Form1"
End Sub

Private Sub cmdOpenDetail_Click()
    GoToDetail
    Form2.Show
End Sub
