Attribute VB_Name = "Case"
Option Explicit

Private Function Accum(ByVal x As Long) As String
    Static arr() As Long
    Static n As Long
    n = n + 1
    ReDim Preserve arr(1 To n)
    arr(n) = x
    Accum = CStr(n) & ":" & CStr(arr(1)) & "-" & CStr(arr(n))
End Function

Private Static Function AllStatic(ByVal stepVal As Long) As Long
    Dim total As Long
    total = total + stepVal
    AllStatic = total
End Function

Private Function RecStatic(ByVal depth As Long) As Long
    Static hits As Long
    hits = hits + 1
    If depth > 1 Then
        RecStatic = RecStatic(depth - 1)
    Else
        RecStatic = hits
    End If
End Function

Public Function Probe() As String
    Dim a As String: a = Accum(10) & "," & Accum(20) & "," & Accum(30)
    Dim b As String: b = CStr(AllStatic(3)) & "," & CStr(AllStatic(4)) & "," & CStr(AllStatic(5))
    Dim c As Long: c = RecStatic(4)
    Probe = "8|" & a & "|" & b & "|" & CStr(c)
End Function
