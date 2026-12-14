VERSION 5.00
Begin VB.Form Form1
   Caption         =   "To-Do List"
   ClientHeight    =   3000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4000
   Begin VB.TextBox txtNew
      Height          =   300
      Left            =   120
      Text            =   ""
      Top             =   120
      Width           =   2000
   End
   Begin VB.ListBox lstTasks
      Height          =   1500
      Left            =   120
      Top             =   600
      Width           =   2000
   End
   Begin VB.CommandButton cmdAdd
      Caption         =   "Add"
      Height          =   300
      Left            =   2280
      Top             =   120
      Width           =   800
   End
   Begin VB.CommandButton cmdRemove
      Caption         =   "Remove"
      Height          =   300
      Left            =   2280
      Top             =   600
      Width           =   800
   End
   Begin VB.CommandButton cmdClear
      Caption         =   "Clear"
      Height          =   300
      Left            =   2280
      Top             =   1080
      Width           =   800
   End
End
Option Explicit

Private Sub cmdAdd_Click()
    If Trim(txtNew.Text) <> "" Then
        lstTasks.AddItem txtNew.Text
        txtNew.Text = ""
    End If
End Sub

Private Sub cmdRemove_Click()
    If lstTasks.ListIndex >= 0 Then
        lstTasks.RemoveItem lstTasks.ListIndex
    End If
End Sub

Private Sub cmdClear_Click()
    lstTasks.Clear
End Sub
