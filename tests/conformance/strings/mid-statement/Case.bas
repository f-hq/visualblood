Attribute VB_Name = "Case"
Option Explicit

Private Function MidErr(ByVal s As String, ByVal st As Long, ByVal ln As Long) As String
    On Error Resume Next
    Mid$(s, st, ln) = "Z"
    MidErr = CStr(Err.Number)
    Err.Clear
End Function

Public Function Probe() As String
    Dim s1 As String
    Dim s2 As String
    Dim s3 As String
    Dim s4 As String
    s1 = "The dog jumps"
    Mid(s1, 5, 3) = "fox"
    s2 = "The dog jumps"
    Mid$(s2, 5) = "COW"
    s3 = "abcdef"
    Mid(s3, 3, 2) = "XYZW"
    s4 = "abcdef"
    Mid(s4, 3, 3) = "X"
    Probe = "8|" & s1 & "|" & s2 & "|" & s3 & "|" & s4 & "|" & MidErr("abc", 0, 1) & "|" & MidErr("abc", 5, 1) & "|" & MidErr("abc", 1, -1)
End Function
