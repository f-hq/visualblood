Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s1 As String: s1 = "abcdef"
    Mid$(s1, 2, 0) = "XY"
    Dim s2 As String: s2 = "abcdef"
    Mid$(s2, 2, 3) = ""
    Dim s3 As String: s3 = "abcdef"
    Mid$(s3, 2, 3) = "Z"
    Dim s4 As String: s4 = "abcdef"
    Mid$(s4, 5, 10) = "12345"
    Dim s5 As String: s5 = "abcdef"
    Mid$(s5, 3) = "PQ"
    Probe = "8|" & s1 & "|" & s2 & "|" & s3 & "|" & s4 & "|" & s5
End Function
