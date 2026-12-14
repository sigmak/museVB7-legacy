' JSON helpers via the VB7 .NET bridge (System.Text.Json).
' NOTE: a real VB6 .bas starts with "Attribute VB_Name = ...".
' That line is omitted here: the VB7 interpreter does not implement
' Attribute statements yet, so it is skipped in all v0.1 samples.

Public Function PeopleToJson() As String
    Dim list As Object
    Set list = DotNet.New("System.Collections.Generic.List`1[System.String]")
    Call DotNet.Invoke(list, "Add", "Alice")
    Call DotNet.Invoke(list, "Add", "Bob")
    Call DotNet.Invoke(list, "Add", "Carol")
    PeopleToJson = DotNet.JsonSerialize(list)
End Function

Public Function JsonFirstName(json As String) As String
    Dim arr
    arr = DotNet.JsonDeserialize(json, "System.Collections.Generic.List`1[System.String]")
    JsonFirstName = arr(0)
End Function

Public Function JsonCount(json As String) As Long
    Dim arr
    arr = DotNet.JsonDeserialize(json, "System.Collections.Generic.List`1[System.String]")
    JsonCount = UBound(arr) + 1
End Function
