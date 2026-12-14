' Error-handling helpers (On Error GoTo / Err).
' NOTE: v0.1 file numbers must be literals (#1). A variable file
' number (Open ... As #f, the usual FreeFile idiom) is not supported:
' the grammar lexes #f as a file-number literal and the interpreter
' tries to parse "f" as an integer.
' NOTE: a real VB6 .bas starts with "Attribute VB_Name = ...".
' That line is omitted here: the VB7 interpreter does not implement
' Attribute statements yet, so it is skipped in all v0.1 samples.

' NOTE: integer division (\) is used here on purpose: in v0.1 the
' interpreter's floating-point division (/) by zero returns Infinity
' (like .NET) instead of raising VB6 error 11, and integer division
' (\) on floating-point operands silently yields 2147483647 instead
' of raising. Only integer division on integer operands raises Err 11
' (via DivideByZeroException), so the form converts with CLng first.
Public Function DivideOrError(a As Long, b As Long, ByRef errNo As Long) As Double
    On Error GoTo Handler
    DivideOrError = a \ b
    errNo = 0
    Exit Function
Handler:
    errNo = Err.Number
    DivideOrError = 0
    Err.Clear
End Function

Public Function OpenMissingErr(path As String) As Long
    On Error GoTo Handler
    Dim line As String
    Open path For Input As #1
    Line Input #1, line
    Close #1
    OpenMissingErr = 0
    Exit Function
Handler:
    OpenMissingErr = Err.Number
    Err.Clear
End Function
