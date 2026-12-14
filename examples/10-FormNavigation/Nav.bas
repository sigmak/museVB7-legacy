' Form-navigation state (shared logic for Form1 / Form2).
' NOTE: a real VB6 .bas starts with "Attribute VB_Name = ...".
' That line is omitted here: the VB7 interpreter does not implement
' Attribute statements yet, so it is skipped in all v0.1 samples.

' NOTE: v0.1 does not support Public/Private module-level variables
' (PrePass: "non dim variables not supported"), so this is Dim, not
' Public. In real VB6 it would be Public so the forms can see it.
Dim CurrentForm As String

Public Sub GoToDetail()
    CurrentForm = "Form2"
End Sub

Public Sub GoBack()
    CurrentForm = "Form1"
End Sub
