Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As String, b As String
    a = CStr(True) & "|" & CStr(False) & "|[" & CStr(Empty) & "]|" & CStr(0.5) & "|" & CStr(-0.5) & "|" & CStr(CByte(7))
    b = CStr(1E-05) & "|" & CStr(1000000000000000#) & "|" & CStr(CDec("0.0000001")) & "|" & CStr(CCur(0.5)) & "|" & CStr(CCur(-0.5))
    Probe = "8|" & a & "||" & b
End Function
