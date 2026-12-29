Attribute VB_Name = "Case"
Option Explicit

Private Sub MutTyped(ByRef s As Single, ByRef c As Currency, ByRef d As Date, ByRef b As Byte)
    s = s + 0.5!
    c = c + 1.25@
    d = d + 2
    b = b + 3
End Sub

Private Sub MutVar(ByRef v As Variant)
    v = v + 1
End Sub

Public Function Probe() As String
    Dim s As Single: s = 1.25!
    Dim c As Currency: c = 2.5@
    Dim d As Date: d = DateSerial(2024, 3, 10)
    Dim b As Byte: b = 7
    MutTyped s, c, d, b
    MutVar s
    MutVar c
    MutVar b
    Probe = "8|" & CStr(s) & "|" & CStr(c) & "|" & Format(d, "yyyy-mm-dd") & "|" & CStr(b)
End Function
