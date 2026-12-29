Attribute VB_Name = "Case"
Option Explicit

Private Static Function Accum(ByVal x As Long) As String
    Dim count As Long
    Dim items() As Long
    count = count + 1
    ReDim Preserve items(1 To count)
    items(count) = x
    Dim i As Long, s As String
    For i = 1 To count
        If i > 1 Then s = s & ","
        s = s & CStr(items(i))
    Next i
    Accum = count & ":" & s
End Function

Public Function Probe() As String
    Probe = "8|" & Accum(10) & "|" & Accum(20) & "|" & Accum(30)
End Function
