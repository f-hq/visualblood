Attribute VB_Name = "Case"
Option Explicit

Private Function TryPart(ByVal n As Variant, ByVal st As Long, ByVal sp As Long, ByVal iv As Long) As String
    On Error Resume Next
    Err.Clear
    Dim r As Variant
    r = Partition(n, st, sp, iv)
    If Err.Number <> 0 Then
        TryPart = "E" & Err.Number
    ElseIf IsNull(r) Then
        TryPart = "NULL"
    Else
        TryPart = "[" & CStr(r) & "]"
    End If
End Function

Public Function Probe() As String
    Dim a As String, b As String
    a = TryPart(0, 0, 100, 10) & "|" & TryPart(-1, 0, 100, 10) & "|" & TryPart(101, 0, 100, 10) & "|" & TryPart(10, 0, 100, 10)
    b = TryPart(5, 0, 100, 1) & "|" & TryPart(Null, 0, 100, 10) & "|" & TryPart(5, 10, 5, 1) & "|" & TryPart(5, 0, 10, 0)
    Probe = "8|" & a & "||" & b
End Function
