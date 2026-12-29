Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim r As String
    r = CStr("5" Like "[!a-z]") & "," & CStr("m" Like "[!a-z]") & "," & _
        CStr("#" Like "[#]") & "," & CStr("3" Like "#") & "," & _
        CStr("?" Like "[?]") & "," & CStr("*" Like "[*]") & "," & _
        CStr("-" Like "[-]") & "," & CStr("" Like "*") & "," & _
        CStr("" Like "?") & "," & CStr("abc" Like "**b**")
    Probe = "8|" & r
End Function
