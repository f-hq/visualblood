Attribute VB_Name = "Case"
Option Explicit
Private Type TagRec
    Code As String * 4
    Items(1 To 2) As String * 3
End Type

Public Function Probe() As String
    Dim s As String * 5
    s = "ab"
    Dim t As String * 5
    t = "123456789"
    Dim r As TagRec
    r.Code = "XY"
    r.Items(1) = "A"
    r.Items(2) = "WXYZ"
    Dim ls As String * 5, rs As String * 5
    LSet ls = "hi"
    RSet rs = "hi"
    Probe = "8|[" & s & "]|[" & t & "]|" & CStr(Len(s)) & "," & CStr(LenB(s)) & "|[" & r.Code & "]|[" & r.Items(1) & "]|[" & r.Items(2) & "]|[" & ls & "]|[" & rs & "]"
End Function
