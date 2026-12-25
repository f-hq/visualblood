Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim b() As Byte
    Dim roundTrip As String
    b = StrConv("AbC", vbFromUnicode)
    roundTrip = StrConv(b, vbUnicode)
    Probe = "8|" & StrConv("hELLO wORLD", vbUpperCase) & "|" & StrConv("hELLO wORLD", vbLowerCase) & "|" & StrConv("hELLO wORLD, test-case", vbProperCase) & "|" & LBound(b) & ":" & UBound(b) & ":" & b(0) & "," & b(1) & "," & b(2) & "|" & roundTrip
End Function
