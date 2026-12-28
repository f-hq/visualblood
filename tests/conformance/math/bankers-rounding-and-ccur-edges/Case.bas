Attribute VB_Name = "Case"
Option Explicit
Public Function Probe() As String
    Dim a As String, b As String, c As String
    a = CStr(CInt(-3.5)) & "," & CStr(CInt(-2.5)) & "," & CStr(CInt(-1.5)) & "," & CStr(CInt(-0.5)) & "," & _
        CStr(CInt(0.5)) & "," & CStr(CInt(1.5)) & "," & CStr(CInt(2.5)) & "," & CStr(CInt(3.5))
    b = CStr(Round(1.25, 1)) & "," & CStr(Round(1.35, 1)) & "," & CStr(Round(2.5, 0)) & "," & CStr(Round(3.5, 0))
    c = CStr(CCur(1.23445)) & "," & CStr(CCur("1.23445")) & "," & CStr(CCur("1.23455")) & "," & CStr(CByte(2.5)) & "," & CStr(CByte(3.5))
    Probe = "8|" & a & "|" & b & "|" & c
End Function
