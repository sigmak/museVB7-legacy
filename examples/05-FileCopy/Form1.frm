VERSION 5.00
Begin VB.Form Form1
   Caption         =   "File Copy"
   ClientHeight    =   2000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4000
   Begin VB.TextBox txtSource
      Height          =   300
      Left            =   120
      Text            =   ""
      Top             =   120
      Width           =   3000
   End
   Begin VB.TextBox txtDest
      Height          =   300
      Left            =   120
      Text            =   ""
      Top             =   600
      Width           =   3000
   End
   Begin VB.CommandButton cmdCopy
      Caption         =   "Copy"
      Height          =   300
      Left            =   120
      Top             =   1080
      Width           =   800
   End
   Begin VB.Label lblStatus
      Caption         =   ""
      Height          =   300
      Left            =   120
      Top             =   1560
      Width           =   3000
   End
End
Option Explicit

Private Sub cmdCopy_Click()
    On Error GoTo Failed
    CopyFileVB txtSource.Text, txtDest.Text
    lblStatus.Caption = "Copied."
    Exit Sub
Failed:
    lblStatus.Caption = "Error " & CStr(Err.Number) & ": " & Err.Description
End Sub
