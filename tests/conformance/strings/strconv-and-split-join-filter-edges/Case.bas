Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim sc As String
    sc = StrConv("hElLo wOrLd", vbUpperCase) & "|" & StrConv("hElLo", vbLowerCase) & "|" & StrConv("hElLo wOrLd", vbProperCase)
    Dim bytes() As Byte: bytes = StrConv("AB!", vbFromUnicode)
    Dim back As String: back = StrConv(bytes, vbUnicode)
    Dim sp0() As String: sp0 = Split("")
    Dim sp2() As String: sp2 = Split("a,b,c,d", ",", 2)
    Dim spEmpty() As String: spEmpty = Split("a,b", "")
    Dim fltIn() As String: fltIn = Filter(Array("apple", "Banana", "Apricot"), "ap", True, vbTextCompare)
    Dim fltOut() As String: fltOut = Filter(Array("apple", "Banana", "Apricot"), "ap", False, vbTextCompare)
    Probe = "8|" & sc & "|u=" & UBound(bytes) & ":" & bytes(0) & "," & back & _
        "|sp=" & UBound(sp0) & "," & UBound(sp2) & ":" & sp2(0) & "/" & sp2(1) & "," & UBound(spEmpty) & ":" & spEmpty(0) & _
        "|fl=" & Join(fltIn, ";") & "/" & Join(fltOut, ";")
End Function
