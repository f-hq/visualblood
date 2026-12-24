Attribute VB_Name = "Case"
Option Explicit

Private Function Tally(ByVal at As Long) As String
    Static fixed(1 To 3) As Long
    Static grown() As Long
    Static calls As New Collection
    If calls.Count = 0 Then ReDim grown(1 To 2)
    calls.Add at
    fixed(at) = fixed(at) + 1
    grown(2) = grown(2) + 10
    Tally = CStr(fixed(1)) & CStr(fixed(2)) & CStr(grown(2)) & CStr(calls.Count) & " "
End Function

Public Function Probe() As String
    Dim a As New StaticCounter
    Dim b As New StaticCounter
    Dim s As String
    s = Tally(1) & Tally(2) & Tally(1)
    s = s & CStr(a.Hit()) & CStr(a.Hit()) & CStr(b.Hit()) & CStr(a.Step3) & CStr(a.Step3) & CStr(b.Step3)
    Probe = CStr(VarType(s)) & "|" & s
End Function
