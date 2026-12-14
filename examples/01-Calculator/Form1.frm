VERSION 5.00
Begin VB.Form Form1
   Caption         =   "Calculator"
   ClientHeight    =   3000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4000
   Begin VB.TextBox txtDisplay
      Height          =   300
      Left            =   120
      Text            =   "0"
      Top             =   120
      Width           =   2000
   End
   Begin VB.CommandButton cmdAdd
      Caption         =   "+"
      Height          =   300
      Left            =   120
      Top             =   600
      Width           =   400
   End
   Begin VB.CommandButton cmdSub
      Caption         =   "-"
      Height          =   300
      Left            =   600
      Top             =   600
      Width           =   400
   End
   Begin VB.CommandButton cmdMul
      Caption         =   "*"
      Height          =   300
      Left            =   1080
      Top             =   600
      Width           =   400
   End
   Begin VB.CommandButton cmdDiv
      Caption         =   "/"
      Height          =   300
      Left            =   1560
      Top             =   600
      Width           =   400
   End
   Begin VB.CommandButton cmdEquals
      Caption         =   "="
      Height          =   300
      Left            =   120
      Top             =   1080
      Width           =   400
   End
   Begin VB.CommandButton cmdClear
      Caption         =   "C"
      Height          =   300
      Left            =   600
      Top             =   1080
      Width           =   400
   End
End
Option Explicit
Dim total As Double
Dim pendingOp As String
Dim freshEntry As Boolean

Private Sub Form_Load()
    total = 0
    pendingOp = ""
    freshEntry = True
    txtDisplay.Text = "0"
End Sub

Private Sub ApplyOp()
    Dim cur As Double
    cur = Val(txtDisplay.Text)
    If pendingOp = "+" Then
        total = total + cur
    ElseIf pendingOp = "-" Then
        total = total - cur
    ElseIf pendingOp = "*" Then
        total = total * cur
    ElseIf pendingOp = "/" Then
        If cur = 0 Then
            txtDisplay.Text = "Error"
            total = 0
            pendingOp = ""
            freshEntry = True
            Exit Sub
        End If
        total = total / cur
    Else
        total = cur
    End If
    txtDisplay.Text = FormatResult(total)
    freshEntry = True
End Sub

Private Sub cmdAdd_Click()
    ApplyOp
    pendingOp = "+"
End Sub

Private Sub cmdSub_Click()
    ApplyOp
    pendingOp = "-"
End Sub

Private Sub cmdMul_Click()
    ApplyOp
    pendingOp = "*"
End Sub

Private Sub cmdDiv_Click()
    ApplyOp
    pendingOp = "/"
End Sub

Private Sub cmdEquals_Click()
    ApplyOp
    pendingOp = ""
End Sub

Private Sub cmdClear_Click()
    total = 0
    pendingOp = ""
    freshEntry = True
    txtDisplay.Text = "0"
End Sub
