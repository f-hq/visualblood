Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s1 As String: s1 = "abcdef"
    Mid(s1, 2, 3) = "XY"
    Dim s2 As String: s2 = "abcdef"
    Mid(s2, 2, 2) = "WXYZ"
    Dim s3 As String: s3 = "abcdef"
    Mid(s3, 5) = "12345"
    Dim s4 As String: s4 = "abcdef"
    Mid$(s4, 3, 2) = ""
    Dim s5 As String: s5 = "abc"
    Dim e1 As Long, e2 As Long
    On Error Resume Next
    Err.Clear: Mid(s5, 5, 1) = "Z": e1 = Err.Number
    Err.Clear: Mid(s5, 0, 1) = "Z": e2 = Err.Number
    On Error GoTo 0
    Probe = "8|" & s1 & "|" & s2 & "|" & s3 & "|" & s4 & "|e=" & CStr(e1) & "," & CStr(e2)
End Function
