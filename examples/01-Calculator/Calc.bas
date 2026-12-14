' Calculator helpers (shared logic for Form1).
' NOTE: a real VB6 .bas starts with "Attribute VB_Name = ...".
' That line is omitted here: the VB7 interpreter does not implement
' Attribute statements yet, so it is skipped in all v0.1 samples.

Public Function FormatResult(v As Double) As String
    FormatResult = Format(v, "0.##")
End Function

Public Function CalcAdd(a As Double, b As Double) As Double
    CalcAdd = a + b
End Function

Public Function CalcSub(a As Double, b As Double) As Double
    CalcSub = a - b
End Function

Public Function CalcMul(a As Double, b As Double) As Double
    CalcMul = a * b
End Function

Public Function CalcDiv(a As Double, b As Double) As Double
    CalcDiv = a / b
End Function
