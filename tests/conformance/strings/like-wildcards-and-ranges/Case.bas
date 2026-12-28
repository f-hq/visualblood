Attribute VB_Name = "Case"
Option Explicit
Public Function Probe() As String
    Dim r As String
    r = CStr("abc" Like "a?c") & "," & CStr("abbc" Like "a*c") & "," & _
        CStr("a5c" Like "a#c") & "," & CStr("axc" Like "a#c") & "," & _
        CStr("m" Like "[a-z]") & "," & CStr("M" Like "[a-z]") & "," & _
        CStr("x" Like "[!0-9]") & "," & CStr("7" Like "[!0-9]") & "," & _
        CStr("a*b" Like "a[*]b") & "," & CStr("axb" Like "a[*]b") & "," & _
        CStr("a[b" Like "a[[]b") & "," & CStr("a#b" Like "a[#]b")
    Probe = "8|" & r
End Function
