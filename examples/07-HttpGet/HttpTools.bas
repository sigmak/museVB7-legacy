' HTTP GET helper via the VB7 .NET bridge (DotNet.HttpGet).
' NOTE: a real VB6 .bas starts with "Attribute VB_Name = ...".
' That line is omitted here: the VB7 interpreter does not implement
' Attribute statements yet, so it is skipped in all v0.1 samples.

Public Function FetchText(url As String) As String
    FetchText = DotNet.HttpGet(url)
End Function
