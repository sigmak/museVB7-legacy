VERSION 5.00
Begin VB.Form Form1
   Caption         =   "ADO Database (MS-SQL)"
   ClientHeight    =   5200
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   8200
   Begin VB.TextBox txtConnection
      Height          =   360
      Left            =   120
      Text            =   "Provider=SQLOLEDB;Data Source=.;Initial Catalog=pubs;Integrated Security=SSPI"
      Top             =   120
      Width           =   7960
   End
   Begin VB.TextBox txtSql
      Height          =   360
      Left            =   120
      Text            =   "SELECT au_id, au_lname, au_fname, city FROM authors"
      Top             =   600
      Width           =   7960
   End
   Begin VB.CommandButton cmdOpen
      Caption         =   "Open"
      Height          =   420
      Left            =   120
      Top             =   1080
      Width           =   1600
   End
   Begin VB.CommandButton cmdAdd
      Caption         =   "AddNew"
      Height          =   420
      Left            =   1880
      Top             =   1080
      Width           =   1600
   End
   Begin VB.DataGrid DataGrid1
      Height          =   3200
      Left            =   120
      Top             =   1680
      Width           =   7960
   End
   Begin VB.Label lblStatus
      Caption         =   "Not connected"
      Height          =   300
      Left            =   120
      Top             =   4920
      Width           =   7960
   End
End
Attribute VB_Name = "Form1"
Option Explicit

Private cn As ADODB.Connection
Private rs As ADODB.Recordset

Private Sub cmdOpen_Click()
    On Error GoTo Failed
    Set cn = New ADODB.Connection
    cn.Open txtConnection.Text
    Set rs = New ADODB.Recordset
    rs.Open txtSql.Text, cn, adOpenStatic, adLockOptimistic
    Set DataGrid1.DataSource = rs
    lblStatus.Caption = rs.RecordCount & " record(s)"
    Exit Sub
Failed:
    lblStatus.Caption = "Error " & Err.Number & ": " & Err.Description
End Sub

Private Sub cmdAdd_Click()
    On Error GoTo Failed
    If rs Is Nothing Then Exit Sub
    rs.AddNew
    rs.Fields("au_id").Value = "999-99-9999"
    rs.Fields("au_lname").Value = "Newman"
    rs.Fields("au_fname").Value = "Paul"
    rs.Fields("city").Value = "Seoul"
    rs.Update
    Set DataGrid1.DataSource = rs
    lblStatus.Caption = rs.RecordCount & " record(s)"
    Exit Sub
Failed:
    lblStatus.Caption = "Error " & Err.Number & ": " & Err.Description
End Sub
