' Notepad file helpers (shared logic for Form1).
' NOTE: a real VB6 .bas starts with "Attribute VB_Name = ...".
' That line is omitted here: the VB7 interpreter does not implement
' Attribute statements yet, so it is skipped in all v0.1 samples.

' NOTE: v0.1 file numbers must be literals (#1). A variable file
' number (Open ... As #f, the usual FreeFile idiom) is not supported:
' the grammar lexes #f as a file-number literal and the interpreter
' tries to parse "f" as an integer.
Dim CurrentFile As String

Public Function LoadNote(path As String) As String
    Dim line As String
    Dim text As String
    Open path For Input As #1
    text = ""
    Do While Not EOF(1)
        Line Input #1, line
        If text = "" Then
            text = line
        Else
            text = text & vbCrLf & line
        End If
    Loop
    Close #1
    LoadNote = text
End Function

Public Sub SaveNote(path As String, text As String)
    Open path For Output As #1
    Print #1, text
    Close #1
End Sub
