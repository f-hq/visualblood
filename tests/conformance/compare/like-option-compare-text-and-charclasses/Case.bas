Attribute VB_Name = "Case"
Option Explicit
Option Compare Text

Public Function Probe() As String
    Dim a As String, b As String
    a = ("abc" Like "ABC") & "|" & ("B" Like "[a-z]") & "|" & ("b" Like "[A-Z]") & "|" & ("5" Like "[!a-z]") & "|" & ("a" Like "[!a-z]")
    b = ("-" Like "[-a]") & "|" & ("-" Like "[a-]") & "|" & ("[" Like "[[]") & "|" & ("" Like "*") & "|" & ("" Like "?") & "|" & IsNull(Null Like "*")
    Probe = "8|" & a & "||" & b
End Function
