Attribute VB_Name = "Case"
Option Explicit
Option Compare Text

Public Function Probe() As String
    Dim a As String, b As String
    a = InStr("Hello", "ELL") & "|" & InStr(1, "Hello", "ELL", vbBinaryCompare) & "|" & InStrRev("Hello", "L") & "|" & Replace("AaBb", "a", "x")
    Dim sp As Variant: sp = Split("aAb", "a")
    Dim fl As Variant: fl = Filter(Array("Apple", "banana", "APRICOT"), "ap")
    Dim sc As String
    Select Case "Hello"
        Case "HELLO": sc = "hit"
        Case Else: sc = "miss"
    End Select
    b = UBound(sp) & ":" & Join(sp, "/") & "|" & UBound(fl) & ":" & Join(fl, "/") & "|" & sc & "|" & ("a" = "A") & "|" & ("a" < "B")
    Probe = "8|" & a & "||" & b
End Function
