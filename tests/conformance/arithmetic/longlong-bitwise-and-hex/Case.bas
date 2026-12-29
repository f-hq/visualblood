Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As LongLong: a = CLngLng("4294967296") ' 2^32
    Dim b As LongLong: b = CLngLng("255")
    Dim rOr As LongLong: rOr = a Or b
    Dim rAnd As LongLong: rAnd = rOr And CLngLng("4294967311")
    Dim rXor As LongLong: rXor = rOr Xor b
    Dim rNot As LongLong: rNot = Not CLngLng("0")
    Probe = "8|" & Hex$(rOr) & "|" & Hex$(rAnd) & "|" & Hex$(rXor) & "|" & Hex$(rNot) & "|" & Oct$(a)
End Function
