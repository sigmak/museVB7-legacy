VERSION 5.00
Begin VB.Form Form1
   Caption         =   "HTTP GET"
   ClientHeight    =   2000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4000
   Begin VB.TextBox txtUrl
      Height          =   300
      Left            =   120
      Text            =   ""
      Top             =   120
      Width           =   3000
   End
   Begin VB.CommandButton cmdFetch
      Caption         =   "Fetch"
      Height          =   300
      Left            =   120
      Top             =   600
      Width           =   800
   End
   Begin VB.TextBox txtResult
      Height          =   900
      Left            =   120
      MultiLine       =   -1
      Text            =   ""
      Top             =   1080
      Width           =   3000
   End
End
Option Explicit

Private Sub cmdFetch_Click()
    On Error GoTo Failed
    txtResult.Text = FetchText(txtUrl.Text)
    Exit Sub
Failed:
    txtResult.Text = "Error " & CStr(Err.Number) & ": " & Err.Description
End Sub
