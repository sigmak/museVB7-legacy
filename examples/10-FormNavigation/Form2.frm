VERSION 5.00
Begin VB.Form Form2
   Caption         =   "Detail Form"
   ClientHeight    =   2000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4000
   Begin VB.Label lblDetail
      Caption         =   "Detail form"
      Height          =   300
      Left            =   120
      Top             =   120
      Width           =   2000
   End
   Begin VB.CommandButton cmdBack
      Caption         =   "Back"
      Height          =   300
      Left            =   120
      Top             =   600
      Width           =   800
   End
End
Option Explicit

Private Sub cmdBack_Click()
    GoBack
    Unload Me
End Sub
