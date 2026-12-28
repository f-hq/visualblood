Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim b() As Byte
    Dim s As String
    Dim emptyLb As Long, emptyUb As Long
    b = "AB"
    s = b
    Dim abInfo As String
    abInfo = CStr(LBound(b)) & "," & CStr(UBound(b)) & "," & CStr(b(0)) & "," & CStr(b(1)) & "," & CStr(b(2)) & "," & CStr(b(3)) & "|" & s & "|" & CStr(b)
    b = ""
    emptyLb = LBound(b)
    emptyUb = UBound(b)
    b = ChrW$(&HE9)
    Dim uInfo As String
    uInfo = CStr(b(0)) & "," & CStr(b(1)) & "|" & CStr(AscW(CStr(b)))
    Probe = "8|" & abInfo & "|" & CStr(emptyLb) & "," & CStr(emptyUb) & "|" & uInfo
End Function
