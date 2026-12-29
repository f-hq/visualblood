Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s As String
    s = CStr("-" Like "[a-]") & "," & CStr("a" Like "[a-]") & "," & CStr("b" Like "[a-]") & "|"
    s = s & CStr("-" Like "[-a]") & "," & CStr("a" Like "[-a]") & "|"
    s = s & CStr("d" Like "[!a-c]") & "," & CStr("b" Like "[!a-c]") & "|"
    s = s & CStr("[" Like "[[]") & "," & CStr("*" Like "[*]") & "," & CStr("#" Like "[#]")
    Probe = "8|" & s
End Function
