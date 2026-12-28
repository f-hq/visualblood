Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s As String
    s = "abcdef"
    Mid$(s, 2, 3) = "XYZ123"
    Dim r1 As String: r1 = s
    Mid$(s, 2, 10) = "q"
    Dim r2 As String: r2 = s
    Mid$(s, 6) = "999"
    Dim r3 As String: r3 = s
    Mid$(s, 3, 2) = ""
    Dim r4 As String: r4 = s
    On Error Resume Next
    Mid$(s, 0, 1) = "a"
    Dim e0 As Long: e0 = Err.Number: Err.Clear
    Mid$(s, 99, 1) = "a"
    Dim e99 As Long: e99 = Err.Number: Err.Clear
    On Error GoTo 0
    Probe = "8|" & r1 & "|" & r2 & "|" & r3 & "|" & r4 & "|e=" & e0 & "," & e99
End Function
