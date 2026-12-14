VERSION 5.00
Begin VB.Form Form1
   Caption         =   "Notepad"
   ClientHeight    =   3000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4000
   Begin VB.TextBox txtMain
      Height          =   2000
      Left            =   120
      MultiLine       =   -1
      Text            =   ""
      Top             =   120
      Width           =   3000
   End
   Begin VB.CommandButton cmdOpen
      Caption         =   "Open"
      Height          =   300
      Left            =   120
      Top             =   2280
      Width           =   800
   End
   Begin VB.CommandButton cmdSave
      Caption         =   "Save"
      Height          =   300
      Left            =   1080
      Top             =   2280
      Width           =   800
   End
End
Option Explicit

Private Sub Form_Load()
    CurrentFile = "notes.txt"
    txtMain.Text = ""
End Sub

Private Sub cmdOpen_Click()
    txtMain.Text = LoadNote(CurrentFile)
End Sub

Private Sub cmdSave_Click()
    SaveNote CurrentFile, txtMain.Text
End Sub
