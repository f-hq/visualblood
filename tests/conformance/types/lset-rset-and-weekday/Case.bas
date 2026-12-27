Attribute VB_Name = "Case"
Option Explicit

Private Type FourBytes
    A As Byte
    B As Byte
    C As Byte
    D As Byte
End Type

Private Type OneLong
    L As Long
End Type

Private Type TwoBytes
    X As Byte
    Y As Byte
End Type

Public Function Probe() As String
    Dim s As String, r As String, s2 As String, r2 As String
    s = "12345"
    LSet s = "AB"
    r = "12345"
    RSet r = "AB"
    s2 = "123"
    LSet s2 = "ABCDE"
    r2 = "123"
    RSet r2 = "ABCDE"

    Dim ol As OneLong, fb As FourBytes, ol2 As OneLong
    ol.L = &H12345678
    LSet fb = ol
    LSet ol2 = fb

    Dim tb As TwoBytes, fb2 As FourBytes
    tb.X = &HAA
    tb.Y = &HBB
    fb2.A = 1: fb2.B = 2: fb2.C = 3: fb2.D = 4
    LSet fb2 = tb

    Probe = "8|[" & s & "]|[" & r & "]|[" & s2 & "]|[" & r2 & "]|" & _
        Hex$(fb.A) & "," & Hex$(fb.B) & "," & Hex$(fb.C) & "," & Hex$(fb.D) & "|" & _
        Hex$(ol2.L) & "|" & _
        Hex$(fb2.A) & "," & Hex$(fb2.B) & "," & Hex$(fb2.C) & "," & Hex$(fb2.D) & "|" & _
        CStr(Weekday(#1/1/2024#))
End Function
