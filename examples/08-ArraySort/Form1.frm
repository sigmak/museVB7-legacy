VERSION 5.00
Begin VB.Form Form1
   Caption         =   "Array Sort"
   ClientHeight    =   2000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4000
   Begin VB.TextBox txtNumbers
      Height          =   300
      Left            =   120
      Text            =   "5,2,9,1,7"
      Top             =   120
      Width           =   3000
   End
   Begin VB.CommandButton cmdSort
      Caption         =   "Sort"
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

Private Sub cmdSort_Click()
    Dim parts
    Dim nums() As Double
    Dim i As Long
    parts = Split(txtNumbers.Text, ",")
    ReDim nums(UBound(parts))
    For i = 0 To UBound(parts)
        nums(i) = Val(parts(i))
    Next i
    BubbleSort nums
    lblResult.Caption = JoinNumbers(nums)
End Sub
