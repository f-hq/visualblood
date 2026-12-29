Attribute VB_Name = "Case"
Option Explicit
Option Compare Text

Public Function Probe() As String
    Dim a As String, b As String
    a = StrComp("abc", "ABC") & "|" & StrComp("abc", "ABC", vbBinaryCompare) & "|" & StrComp("abc", "ABC", vbTextCompare)
    b = ("abc" = "ABC") & "|" & ("abc" < "ABD") & "|" & IsNull(StrComp(Null, "a")) & "|" & IsNull(StrComp("a", Null))
    Probe = "8|" & a & "||" & b
End Function
