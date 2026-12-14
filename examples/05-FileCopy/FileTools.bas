' File-copy helpers via the VB7 .NET bridge (System.IO.File).
' This is the v0.1 replacement for VB6 Declare-based file APIs.
' NOTE: a real VB6 .bas starts with "Attribute VB_Name = ...".
' That line is omitted here: the VB7 interpreter does not implement
' Attribute statements yet, so it is skipped in all v0.1 samples.

Public Sub CopyFileVB(src As String, dst As String)
    Call DotNet.Call("System.IO.File", "Copy", src, dst, True)
End Sub

Public Function FileExistsVB(path As String) As Boolean
    FileExistsVB = DotNet.Call("System.IO.File", "Exists", path)
End Function

Public Function ReadFileVB(path As String) As String
    ReadFileVB = DotNet.Call("System.IO.File", "ReadAllText", path)
End Function
