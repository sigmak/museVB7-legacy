VERSION 5.00
Begin VB.Form Form1
   Caption         =   "JSON Reader"
   ClientHeight    =   2000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4000
   Begin VB.TextBox txtJson
      Height          =   300
      Left            =   120
      Text            =   ""
      Top             =   120
      Width           =   3000
   End
   Begin VB.CommandButton cmdLoad
      Caption         =   "Build JSON"
      Height          =   300
      Left            =   120
      Top             =   600
      Width           =   1200
   End
   Begin VB.Label lblFirst
      Caption         =   ""
      Height          =   300
      Left            =   120
      Top             =   1080
      Width           =   3000
   End
   Begin VB.Label lblCount
      Caption         =   ""
      Height          =   300
      Left            =   120
      Top             =   1560
      Width           =   3000
   End
End
Option Explicit

Private Sub cmdLoad_Click()
    Dim json As String
    json = PeopleToJson()
    txtJson.Text = json
    lblFirst.Caption = "First: " & JsonFirstName(json)
    lblCount.Caption = "Count: " & CStr(JsonCount(json))
End Sub
