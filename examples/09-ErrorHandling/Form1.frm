VERSION 5.00
Begin VB.Form Form1
   Caption         =   "Error Handling"
   ClientHeight    =   2000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4000
   Begin VB.TextBox txtA
      Height          =   300
      Left            =   120
      Text            =   "10"
      Top             =   120
      Width           =   800
   End
   Begin VB.TextBox txtB
      Height          =   300
      Left            =   1080
      Text            =   "0"
      Top             =   120
      Width           =   800
   End
   Begin VB.CommandButton cmdDivide
      Caption         =   "Divide"
      Height          =   300
      Left            =   120
      Top             =   600
      Width           =   800
   End
   Begin VB.Label lblResult
      Caption         =   ""
      Height          =   300
      Left            =   120
      Top             =   1080
      Width           =   3000
   End
End
Option Explicit

Private Sub cmdDivide_Click()
    Dim errNo As Long
    Dim result As Double
    result = DivideOrError(CLng(Val(txtA.Text)), CLng(Val(txtB.Text)), errNo)
    If errNo = 0 Then
        lblResult.Caption = "Result: " & Format(result, "0.##")
    Else
        lblResult.Caption = "Error " & CStr(errNo)
    End If
End Sub
