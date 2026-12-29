Attribute VB_Name = "Case"
Option Explicit
Option Compare Text

Public Function Probe() As String
    Dim a As Boolean, b As Boolean, c As Boolean
    a = ("ABC" Like "a?c")
    b = ("B" Like "[a-c]")
    c = ("abc" = "ABC")
    Dim r As String: r = Replace("Foo foo FOO", "foo", "X")
    Dim p1 As Long: p1 = InStr("Hello World", "WORLD")
    Dim p2 As Long: p2 = InStrRev("abABab", "AB")
    Dim sp() As String: sp = Split("aXbXc", "x")
    Dim fl() As String: fl = Filter(Array("Cat", "dog", "CAR"), "ca")
    Dim sc As Long: sc = StrComp("abc", "ABC")
    Probe = "8|" & a & "," & b & "," & c & "|" & r & "|" & p1 & "," & p2 & "|" & Join(sp, "-") & "|" & Join(fl, "-") & "|" & sc
End Function
