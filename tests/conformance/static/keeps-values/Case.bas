Attribute VB_Name = "Case"
Option Explicit

Private Function NextId() As Long
    Static n As Long
    n = n + 1
    NextId = n
End Function

Private Function Trail(ByVal word As String) As String
    Static seen As String, count As Integer, last
    If IsEmpty(last) Then last = "first"
    count = count + 1
    seen = seen & word
    Trail = last & CStr(count) & seen & " "
    last = word
End Function

Private Function Depth(ByVal left As Long) As Long
    Static calls As Long
    calls = calls + 1
    If left > 0 Then Depth = Depth(left - 1) Else Depth = calls
End Function

Private Static Function AllStatic() As String
    Dim a As Long
    Dim b As String
    a = a + 1
    b = b & "x"
    AllStatic = CStr(a) & b
End Function

Private Function InBlock(ByVal grow As Boolean) As Long
    If grow Then
        Static size As Long
        size = size + 5
    End If
    InBlock = size
End Function

Public Function Probe() As String
    Dim s As String
    s = CStr(NextId()) & CStr(NextId()) & CStr(NextId()) & " " & Trail("a") & Trail("b")
    s = s & CStr(Depth(3)) & " " & CStr(Depth(1)) & " " & AllStatic() & AllStatic() & " "
    s = s & CStr(InBlock(False)) & CStr(InBlock(True)) & CStr(InBlock(True)) & CStr(InBlock(False))
    Probe = CStr(VarType(s)) & "|" & s
End Function
