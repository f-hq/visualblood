Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As LongLong, b As LongLong
    a = 100000000000^
    b = 7^
    Dim m1 As LongLong, q1 As LongLong, m2 As LongLong
    m1 = a Mod b
    q1 = a \ b
    m2 = (-a) Mod b
    Dim x As LongLong, y As LongLong
    x = &H123456789A^
    y = &H00FF00FF00^
    Probe = "8|" & CStr(q1) & "," & CStr(m1) & "," & CStr(m2) & "|" & Hex$(x And y) & "|" & Hex$(x Xor y) & "|" & CStr(Not 0^)
End Function
