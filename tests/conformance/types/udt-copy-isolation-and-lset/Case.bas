Attribute VB_Name = "Case"
Option Explicit

Private Type RecA
    x As Long
    arr(1 To 2) As Long
    s As String
End Type

Private Type PackSrc
    a As Byte
    b As Byte
    c As Byte
    d As Byte
End Type

Private Type PackDst
    lo As Integer
    hi As Integer
End Type

Public Function Probe() As String
    Dim a As RecA, b As RecA
    a.x = 10: a.arr(1) = 20: a.s = "orig"
    b = a
    b.x = 99: b.arr(1) = 88: b.s = "copy"

    Dim ps As PackSrc, pd As PackDst
    ps.a = &H34: ps.b = &H12: ps.c = &H78: ps.d = &H56
    LSet pd = ps

    Probe = "8|" & CStr(a.x) & "," & CStr(a.arr(1)) & "," & a.s & "|" & _
        CStr(b.x) & "," & CStr(b.arr(1)) & "," & b.s & "|" & _
        Hex$(pd.lo) & "," & Hex$(pd.hi)
End Function
