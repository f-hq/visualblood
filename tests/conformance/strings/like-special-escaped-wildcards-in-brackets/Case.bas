Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As String, b As String
    a = ("*" Like "[*]") & "|" & ("a" Like "[*]") & "|" & ("?" Like "[?]") & "|" & ("a" Like "[?]") & "|" & ("#" Like "[#]") & "|" & ("5" Like "[#]")
    b = ("5" Like "#") & "|" & ("a" Like "#") & "|" & ("0" Like "[!0-9]") & "|" & ("x" Like "[!0-9]") & "|" & ("a" Like "a[]") & "|" & ("" Like "[]")
    Probe = "8|" & a & "||" & b
End Function
