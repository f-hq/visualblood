Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim r As String
    r = ("b" Like "[!a-c]") & "," & ("d" Like "[!a-c]") & "," & ("-" Like "[-]") & "," & ("-" Like "[a-]") & "," & ("-" Like "[-a]")
    r = r & "|" & ("?" Like "[?]") & "," & ("a" Like "[?]") & "," & ("*" Like "[*]") & "," & ("#" Like "[#]") & "," & ("[" Like "[[]")
    r = r & "|" & ("" Like "*") & "," & ("" Like "?") & "," & ("" Like "[]") & "," & ("a" Like "[]") & "," & IsNull(Null Like "*")
    Probe = "8|" & r
End Function
