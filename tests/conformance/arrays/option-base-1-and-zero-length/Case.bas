Attribute VB_Name = "Case"
Option Explicit
Option Base 1
Public Function Probe() As String
    Dim f(3) As Long
    Dim d() As Long
    ReDim d(4)
    Dim a As Variant: a = Array(10, 20)
    Dim e As Variant: e = Array()
    Dim s() As String: s = Split("x,y", ",")
    Dim es() As String: es = Split("", ",")
    Probe = "8|" & CStr(LBound(f)) & ":" & CStr(UBound(f)) & "|" & _
            CStr(LBound(d)) & ":" & CStr(UBound(d)) & "|" & _
            CStr(LBound(a)) & ":" & CStr(UBound(a)) & "|" & _
            CStr(LBound(e)) & ":" & CStr(UBound(e)) & "|" & _
            CStr(LBound(s)) & ":" & CStr(UBound(s)) & "|" & _
            CStr(LBound(es)) & ":" & CStr(UBound(es))
End Function
