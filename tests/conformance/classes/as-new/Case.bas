Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As New LazyItem
    Dim s As String
    LazyCount = 0
    s = CStr(LazyCount) & " "
    a.Num = 3
    s = s & CStr(LazyCount) & CStr(a.Num) & " "
    Set a = Nothing
    s = s & CStr(a Is Nothing) & CStr(LazyCount) & CStr(a.Num) & " "
    a.Inner.Num = 8
    s = s & CStr(a.Inner.Num) & CStr(LazyCount)
    Probe = CStr(VarType(s)) & "|" & s
End Function
