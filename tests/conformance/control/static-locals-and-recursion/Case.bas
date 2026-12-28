Attribute VB_Name = "Case"
Option Explicit

Private Function NextId() As Long
    Static n As Long
    n = n + 1
    NextId = n
End Function

Private Static Function Accum(ByVal x As Long) As String
    Dim sum As Long
    Dim tag As String
    sum = sum + x
    tag = tag & CStr(x)
    Accum = CStr(sum) & ":" & tag
End Function

Private Function FactCount(ByVal n As Long, ByRef calls As Long) As Long
    Static totalCalls As Long
    totalCalls = totalCalls + 1
    calls = totalCalls
    If n <= 1 Then
        FactCount = 1
    Else
        FactCount = n * FactCount(n - 1, calls)
    End If
End Function

Public Function Probe() As String
    Dim a As String: a = NextId() & "," & NextId() & "," & NextId()
    Dim b As String: b = Accum(2) & "|" & Accum(5) & "|" & Accum(3)
    Dim c1 As Long, c2 As Long
    Dim f1 As Long: f1 = FactCount(4, c1)
    Dim f2 As Long: f2 = FactCount(3, c2)
    Probe = "8|" & a & "|" & b & "|" & f1 & ":" & c1 & "," & f2 & ":" & c2
End Function
