' Array sort helpers (bubble sort + join).
' NOTE: a real VB6 .bas starts with "Attribute VB_Name = ...".
' That line is omitted here: the VB7 interpreter does not implement
' Attribute statements yet, so it is skipped in all v0.1 samples.

Public Sub BubbleSort(arr)
    Dim i As Long
    Dim j As Long
    Dim tmp
    For i = LBound(arr) To UBound(arr) - 1
        For j = i + 1 To UBound(arr)
            If arr(j) < arr(i) Then
                tmp = arr(i)
                arr(i) = arr(j)
                arr(j) = tmp
            End If
        Next j
    Next i
End Sub

Public Function JoinNumbers(arr) As String
    Dim i As Long
    Dim s As String
    s = ""
    For i = LBound(arr) To UBound(arr)
        If i > LBound(arr) Then
            s = s & ","
        End If
        s = s & CStr(arr(i))
    Next i
    JoinNumbers = s
End Function
