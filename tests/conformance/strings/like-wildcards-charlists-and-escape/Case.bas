Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim r As String
    r = CStr("abc" Like "a?c") & "," & CStr("abbc" Like "a*c") & "," & CStr("a5c" Like "a#c") & "," & CStr("axc" Like "a#c")
    r = r & "|" & CStr("m" Like "[a-z]") & "," & CStr("M" Like "[a-z]") & "," & CStr("5" Like "[!a-z]")
    r = r & "|" & CStr("[" Like "[[]") & "," & CStr("*" Like "[*]") & "," & CStr("?" Like "[?]") & "," & CStr("#" Like "[#]")
    r = r & "|" & CStr("-" Like "[-a]") & "," & CStr("-" Like "[a-]") & "," & CStr("" Like "") & "," & CStr("" Like "*")
    Probe = "8|" & r
End Function
