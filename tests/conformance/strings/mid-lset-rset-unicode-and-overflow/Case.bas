Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s As String
    s = "abcdef"
    Mid$(s, 2, 0) = "ZZ"
    Dim s1 As String: s1 = s
    Mid$(s, 3, 2) = "XY"
    Dim e1 As Long
    On Error Resume Next
    Mid$(s, 99, 1) = "Q"
    e1 = Err.Number
    Err.Clear
    On Error GoTo 0
    Dim f1 As String * 5, f2 As String * 5
    LSet f1 = "hi"
    RSet f2 = "hi"
    Dim v1 As String: v1 = "12345"
    LSet v1 = "ab"
    Dim v2 As String: v2 = "12345"
    RSet v2 = "ab"
    Probe = "8|" & s1 & "|" & s & "|e=" & e1 & "|[" & f1 & "][" & f2 & "][" & v1 & "][" & v2 & "]"
End Function
